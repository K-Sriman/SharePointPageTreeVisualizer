/**
 * Represents a single page from SharePoint Pages library
 */
export interface IPageItem {
  id: string;                    // Page ID (GUID)
  title: string;                 // Page title
  fileName: string;              // File name (without .aspx)
  parentPageTitle?: string;      // Parent page title (from custom Parent column)
  serverRelativeUrl: string;     // URL to navigate to the page
  isLoading?: boolean;           // Loading state when fetching children
  hasChildren?: boolean;         // Whether page has child pages
}

/**
 * Represents a page node in the tree hierarchy
 */
export interface IPageTreeNode extends IPageItem {
  children: IPageTreeNode[];     // Child pages (populated on expand)
  level: number;                 // Nesting depth (0 = root)
  isExpanded?: boolean;          // Whether node is currently expanded
}

/**
 * Root hierarchy data
 */
export interface IPageHierarchy {
  rootPages: IPageTreeNode[];    // Top-level pages (no parent or filtered root)
  allPagesMap: Map<string, IPageItem>; // Lookup map: title -> IPageItem
  errors: string[];              // Any warnings/errors during tree building
}
