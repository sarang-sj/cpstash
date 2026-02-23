import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName,
  ApplicationCustomizerContext
} from '@microsoft/sp-application-base';
import * as React from 'react';
import * as ReactDOM from 'react-dom';
import * as strings from 'SidebarAgentApplicationCustomizerStrings';
import SidePanel from './components/SidePanel/SidePanel';
import {
  ISidebarAgentApplicationCustomizerProperties,
  ISidebarAgentState
} from './models/ISidebarAgentProperties';

const LOG_SOURCE: string = 'SidebarAgentApplicationCustomizer';

/**
 * Floating round launcher button — bottom-right, animated ring, hover burst.
 */
// AIPillLauncher.tsx (or inline in your extension file)

const AIPillLauncher: React.FC<{
  onClick: () => void;
  hidden?: boolean;
  offsetRight?: number;
  offsetBottom?: number;
  height?: number;          // pill height (auto widths to content)
  c1?: string;              // theme green 1
  c2?: string;              // theme green 2
  c3?: string;              // optional teal accent
  label?: string;           // default "AI"
}> = ({
  onClick,
  hidden,
  offsetRight = 24,
  offsetBottom = 24,
  height = 40,
  c1 = '#12D8B1',          // tune to your portal green
  c2 = '#00A98F',
  c3 = '#2AD9C8',
  label = 'AI'
}) => {
  if (hidden) return null;

  const r = Math.round(height / 2);
  const icon = Math.max(14, Math.floor(height * 0.40)); // icon scales with height
  const padX = Math.max(10, Math.floor(height * 0.30)); // tight side padding

  const css = `
  .ai-pill-wrap{
    position:fixed;
    right:${offsetRight}px;
    bottom:calc(env(safe-area-inset-bottom,0) + ${offsetBottom}px);
    z-index:2147483000;
  }
  .ai-pill{
    position:relative;
    display:inline-flex;
    align-items:center;
    gap:${Math.max(6, Math.floor(height * 0.15))}px;
    height:${height}px;
    padding:0 ${padX}px;
    border-radius:${r}px;
    border:none;
    cursor:pointer;
    outline:none;
    /* Animated gradient background (no ring, no glow) */
    background: linear-gradient(120deg, ${c1}, ${c2}, ${c3});
    background-size: 200% 200%;
    animation: ai-grad-move 6s ease-in-out infinite alternate;
    color:#fff;
    white-space:nowrap;
    box-shadow:none; /* no pedestal */
  }
  .ai-pill:focus-visible{
    outline:2px solid ${c1}80; outline-offset:2px;
  }

  /* Soft sheen sweep on hover only (no base) */
  .ai-sheen{
    position:absolute; inset:0; border-radius:${r}px; pointer-events:none;
    background: linear-gradient(120deg, transparent 0%, rgba(255,255,255,.25) 50%, transparent 100%);
    transform: translateX(-120%);
    transition: transform .6s ease;
    mix-blend-mode: screen;
  }
  .ai-pill:hover .ai-sheen{ transform: translateX(120%); }

  .ai-icon{ width:${icon}px; height:${icon}px; display:block; color:#ffffff }
  .ai-sparkle{ transform-origin:center; animation: ai-twinkle 1.8s ease-in-out infinite; }
  .ai-label{ font-weight:700; letter-spacing:.2px; }

  @keyframes ai-grad-move {
    0%   { background-position: 0% 50%; filter: brightness(1); }
    100% { background-position: 100% 50%; filter: brightness(1.02); }
  }
  @keyframes ai-twinkle {
    0%,100% { opacity:.8; transform: scale(1); }
    50%     { opacity:1;  transform: scale(1.12); }
  }
  @media (prefers-reduced-motion: reduce) {
    .ai-pill{ animation:none }
    .ai-sparkle{ animation:none }
    .ai-sheen{ transition:none }
  }
  `;

  return (
    <div className="ai-pill-wrap">
      <style>{css}</style>
      <button className="ai-pill" onClick={onClick} aria-label="Open AI assistant" title="Open AI assistant">
        <span className="ai-sheen" aria-hidden="true" />
        {/* Sparkle icon + label (tight to content) */}
        <svg className="ai-icon" viewBox="0 0 24 24" aria-hidden="true">
          <path className="ai-sparkle" fill="currentColor"
            d="M12 2l2 4.2 4.6 1.1-4.6 1.1L12 13l-2-4.6L5.4 7.3 10 6.2 12 2zm-5.6 11.8l.9 2 .1.2 2.1.5-2.1.5-.1.2-.9 2-.9-2-.1-.2-2.1-.5 2.1-.5.1-.2.9-2zm12.5.6l.7 1.5 1.7.4-1.7.4-.7 1.5-.7-1.5-1.7-.4 1.7-.4.7-1.5z"/>
        </svg>
        <span className="ai-label">{label}</span>
      </button>
    </div>
  );
};






class SidebarAgentComponent extends React.Component<
  { properties: ISidebarAgentApplicationCustomizerProperties; context: ApplicationCustomizerContext },
  ISidebarAgentState
> {
  constructor(props: { properties: ISidebarAgentApplicationCustomizerProperties; context: ApplicationCustomizerContext }) {
    super(props);
    const user = props.context?.pageContext?.user;
    this.state = {
      isPanelOpen: false,
      currentUserLogin: user ? (user.loginName || (user as any).email) : undefined,
      chatKey: 0
    };
  }

  private _togglePanel = (): void => {
    this.setState({ isPanelOpen: !this.state.isPanelOpen });
  };

  private _onPanelDismiss = (): void => {
    this.setState({ isPanelOpen: false });
  };

  private _startNewConversation = (): void => {
    this.setState(prevState => ({ chatKey: prevState.chatKey + 1 }));
  };

  private _getBaseUrl = (): string => {
    const context = this.props.context;
    if (context?.pageContext?.web?.absoluteUrl) return context.pageContext.web.absoluteUrl;
    return window.location.origin;
  };

  public render(): React.ReactElement {
    const { isPanelOpen } = this.state;
    const { properties } = this.props;

    // const agentTitle = properties.agentTitle || 'Assistant';

    const hasRequiredProps =
      properties.appClientId &&
      properties.tenantId &&
      (properties.directConnectUrl ||
        (properties.agentIdentifier && properties.environmentId));

    if (!hasRequiredProps) {
      return (
        <div style={{ padding: '10px', background: '#f3f2f1', color: '#d83b01' }}>
          <strong>Configuration Error:</strong> Missing required properties. Please configure
          <code> appClientId</code>, <code>tenantId</code>, and either <code>directConnectUrl</code> OR both
          <code> agentIdentifier</code> and <code>environmentId</code>.
        </div>
      );
    }

    // No top bar anymore — only a floating launcher + the SidePanel
    const c1 = properties.launcherThemeColor1 ?? '#0025faff';
    const c2 = properties.launcherThemeColor2 ?? '#0043fcff';
    const c3 = properties.launcherThemeAccent ?? '#09505eff';
    return (
      <div>
        <AIPillLauncher
          onClick={this._togglePanel}
          hidden={isPanelOpen}                             // fully gone when panel is open
          offsetRight={properties.launcherOffsetRightPx ?? 24}
          offsetBottom={properties.launcherOffsetBottomPx ?? 24}
          height={42}                                      // adjust: 38–46 for your taste
          c1={c1} c2={c2} c3={c3}
          label="UP AI"
        />

        <SidePanel
          isOpen={isPanelOpen}
          properties={properties}
          currentUserLogin={this.state.currentUserLogin}
          baseUrl={this._getBaseUrl()}
          onDismiss={this._onPanelDismiss}
          onNewConversation={this._startNewConversation}
          chatKey={this.state.chatKey}
        />
      </div>
    );
  }
}

export default class SidebarAgentApplicationCustomizer
  extends BaseApplicationCustomizer<ISidebarAgentApplicationCustomizerProperties> {

  private _topPlaceholder?: PlaceholderContent;
  private _reactContainer?: HTMLDivElement;

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    if (!this.properties.appClientId || !this.properties.tenantId) {
      Log.error(LOG_SOURCE, new Error('appClientId and tenantId are required properties.'));
      return Promise.reject('Missing required properties: appClientId and tenantId');
    }
    if (!this.properties.directConnectUrl && (!this.properties.agentIdentifier || !this.properties.environmentId)) {
      Log.error(LOG_SOURCE, new Error('Either directConnectUrl OR both agentIdentifier and environmentId must be provided.'));
      return Promise.reject('Missing required properties: Either provide directConnectUrl OR both agentIdentifier and environmentId');
    }

    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceholders);
    this._renderPlaceholders();
    return Promise.resolve();
  }

  private _renderPlaceholders(): void {
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top, { onDispose: this._onDispose });

      if (!this._topPlaceholder) {
        Log.warn(LOG_SOURCE, 'Top placeholder not available.');
        return;
      }

      if (this._topPlaceholder.domElement) {
        // Ensure the placeholder doesn't show any bar — our child is position:fixed
        this._topPlaceholder.domElement.innerHTML = '';
        this._topPlaceholder.domElement.style.background = 'transparent';
        this._topPlaceholder.domElement.style.padding = '0';
        this._topPlaceholder.domElement.style.margin = '0';
        this._reactContainer = document.createElement('div');
        this._topPlaceholder.domElement.appendChild(this._reactContainer);

        const element: React.ReactElement = React.createElement(
          SidebarAgentComponent,
          { properties: this.properties, context: this.context }
        );

        ReactDOM.render(element, this._reactContainer);
      }
    }
  }

  private _onDispose = (): void => {
    if (this._reactContainer) {
      try { ReactDOM.unmountComponentAtNode(this._reactContainer); } catch { /* noop */ }
      this._reactContainer = undefined;
    }
    Log.info(LOG_SOURCE, 'Disposed Top placeholder content.');
  };
}
