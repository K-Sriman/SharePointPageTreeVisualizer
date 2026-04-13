import { SPFI } from '@pnp/sp';

export interface ISharePointPageTreeVisualizerProps {
  sp: SPFI;                      // PnP/sp instance for SharePoint data access
  libraryTitle: string;           // SharePoint list display name
  parentColumnName: string;       // Column name for parent page reference
  rootPageName?: string;          // Optional root page filter
  expandAllByDefault?: boolean;   // Expand all by default
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
