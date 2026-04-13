import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import { IPageItem, IPageTreeNode, IPageHierarchy } from '../models/IPageItem';

interface ISharePointPageItem {
  ID: number;
  Title: string;
  FileLeafRef: string;
  ServerRelativeUrl: string;
  [key: string]: unknown; // Allow dynamic properties for parent column
}

/**
 * Service for fetching and managing SharePoint page hierarchy
 */
export class PageDataService {
  private sp: SPFI;
  private libraryTitle: string;
  private parentColumnName: string;
  private allPages: IPageItem[] = []; // Store all pages for hierarchy queries
  private pageCache: Map<string, IPageItem> = new Map();
  private childrenCache: Map<string, IPageItem[]> = new Map();

  constructor(sp: SPFI, libraryTitle: string, parentColumnName: string = 'ParentPageTitle') {
    this.sp = sp;
    this.libraryTitle = libraryTitle;
    this.parentColumnName = parentColumnName;
  }

  /**
   * Fetch all pages from the specified SharePoint library
   */
  private async getAllPages(): Promise<IPageItem[]> {
    try {
      // Query the list for all pages with their title and parent column
      const items = await this.sp.web.lists.getByTitle(this.libraryTitle).items
        .top(5000)();

      return items.map((item: ISharePointPageItem) => ({
        id: item.ID.toString(),
        title: item.Title,
        fileName: item.FileLeafRef?.replace('.aspx', '') || '',
        parentPageTitle: (item[this.parentColumnName] as string) || undefined,
        serverRelativeUrl: item.ServerRelativeUrl || '',
      }));
    } catch (error) {
      console.error(`Failed to fetch pages from ${this.libraryTitle}:`, error);
      throw new Error(`Unable to retrieve pages from library: ${error}`);
    }
  }

  /**
   * Build a tree hierarchy from flat list of pages
   * Uses parent column value to determine hierarchy, not page existence
   */
  private buildHierarchy(pages: IPageItem[], rootPageTitle?: string): IPageHierarchy {
    const errors: string[] = [];
    const allPagesMap = new Map<string, IPageItem>();
    const rootPages: IPageTreeNode[] = [];

    // Index all pages by title
    pages.forEach(page => {
      allPagesMap.set(page.title.toLowerCase(), page);
    });

    /**
     * Build tree node for a page
     */
    const buildNode = (page: IPageItem, level: number): IPageTreeNode => {
      const pageKey = page.title.toLowerCase();

      return {
        ...page,
        children: [], // Children loaded on expand (lazy loading)
        level,
        isExpanded: false,
        hasChildren: pages.some(p => p.parentPageTitle?.toLowerCase() === pageKey),
      };
    };

    // If rootPageTitle is specified, show only its children (single level)
    if (rootPageTitle) {
      // Find all pages that have rootPageTitle as their parent
      pages.forEach(page => {
        if (page.parentPageTitle?.toLowerCase() === rootPageTitle.toLowerCase()) {
          const node = buildNode(page, 0);
          rootPages.push(node);
        }
      });
    } else {
      // No root specified: show all pages with no parent (or parent value doesn't resolve to any page)
      pages.forEach(page => {
        // Root pages are those with no parentPageTitle value
        if (!page.parentPageTitle || page.parentPageTitle.trim() === '') {
          const node = buildNode(page, 0);
          rootPages.push(node);
        }
      });
    }

    return {
      rootPages,
      allPagesMap,
      errors,
    };
  }

  /**
   * Get child pages for a specific parent page (lazy load on expand)
   */
  async getChildPagesForParent(parentPageTitle: string): Promise<IPageItem[]> {
    // Check cache
    const cacheKey = parentPageTitle.toLowerCase();
    if (this.childrenCache.has(cacheKey)) {
      return this.childrenCache.get(cacheKey) || [];
    }

    try {
      // Query for pages with this parent title using the configurable column name
      const items = await this.sp.web.lists.getByTitle(this.libraryTitle).items
        .filter(`${this.parentColumnName} eq '${parentPageTitle.replace(/'/g, "''")}'`)
        .top(5000)();

      const children: IPageItem[] = items.map((item: ISharePointPageItem) => ({
        id: item.ID.toString(),
        title: item.Title,
        fileName: item.FileLeafRef?.replace('.aspx', '') || '',
        parentPageTitle: (item[this.parentColumnName] as string) || undefined,
        serverRelativeUrl: item.ServerRelativeUrl || '',
      }));

      // Cache the result
      this.childrenCache.set(cacheKey, children);
      return children;
    } catch (error) {
      console.error(`Failed to fetch child pages for ${parentPageTitle}:`, error);
      return [];
    }
  }

  /**
   * Main method: Get complete page hierarchy
   */
  async getPageHierarchy(rootPageTitle?: string): Promise<IPageHierarchy> {
    try {
      // Fetch all pages
      const allPages = await this.getAllPages();
      this.allPages = allPages; // Store for later use in expandNode
      
      // Build hierarchy
      const hierarchy = this.buildHierarchy(allPages, rootPageTitle);

      // Cache all pages
      hierarchy.allPagesMap.forEach((page, key) => {
        this.pageCache.set(key, page);
      });

      return hierarchy;
    } catch (error) {
      console.error(`Error in getPageHierarchy:`, error);
      return {
        rootPages: [],
        allPagesMap: new Map(),
        errors: [`Failed to load page hierarchy: ${error}`],
      };
    }
  }

  /**
   * Populate children for a tree node (on expand)
   */
  async expandNode(node: IPageTreeNode): Promise<IPageTreeNode[]> {
    if (node.children.length > 0) {
      // Already loaded
      return node.children;
    }

    try {
      const childPages = await this.getChildPagesForParent(node.title);
      
      const childNodes: IPageTreeNode[] = childPages.map(page => {
        // Check if this child page has any children of its own
        const pageKey = page.title.toLowerCase();
        const pageHasChildren = this.allPages.some(p => 
          p.parentPageTitle?.toLowerCase() === pageKey
        );
        
        return {
          ...page,
          children: [],
          level: node.level + 1,
          isExpanded: false,
          hasChildren: pageHasChildren,
        };
      });

      // Update cache for child counts
      childPages.forEach(child => {
        this.pageCache.set(child.title.toLowerCase(), child);
      });

      return childNodes;
    } catch (error) {
      console.error(`Error expanding node ${node.title}:`, error);
      return [];
    }
  }

  /**
   * Clear caches
   */
  clearCache(): void {
    this.pageCache.clear();
    this.childrenCache.clear();
  }
}


