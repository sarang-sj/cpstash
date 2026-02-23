export interface ISidebarAgentApplicationCustomizerProperties {
  appClientId: string;
  tenantId: string;
  environmentId?: string;
  agentIdentifier?: string;
  directConnectUrl?: string;
  showTyping?: boolean;
  headerBackgroundColor?: string;
  agentTitle?: string;
  greetingMessage?: string;


  launcherImageUrl?: string;          // URL of your round image (PNG/SVG/JPG/GIF)
  launcherSizePx?: number;            // default 56
  launcherOffsetRightPx?: number;     // default 24
  launcherOffsetBottomPx?: number;

  launcherThemeColor1?: string; // e.g. "#12D8B1" (bright mint)
  launcherThemeColor2?: string; // e.g. "#00A98F" (deep teal)
  launcherThemeAccent?: string; // e.g. "#16BFDF" (optional blue-green accent)
}

export interface ISidebarAgentState {
  isPanelOpen: boolean;
  currentUserLogin?: string;
  chatKey: number;
}

export interface ISidePanelProps {
  isOpen: boolean;
  properties: ISidebarAgentApplicationCustomizerProperties;
  currentUserLogin?: string;
  baseUrl?: string;
  onDismiss: () => void;
  onNewConversation: () => void;
  chatKey: number;
}