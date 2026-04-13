import * as React from 'react';
import { IPageTreeNode, IPageHierarchy } from '../models/IPageItem';
import { PageDataService } from '../services/PageDataService';
import { TreeNode } from './TreeNode';
import styles from './PageTree.module.scss';
import { Spinner, SpinnerSize } from '@fluentui/react';
import { SPFI } from '@pnp/sp';

export interface IPageTreeProps {
  sp: SPFI;
  libraryTitle: string;
  parentColumnName: string;
  rootPageName?: string;
  expandAllByDefault?: boolean;
  onPageNavigation?: (pageUrl: string) => void;
}

export interface IPageTreeState {
  hierarchy: IPageHierarchy | undefined;
  loading: boolean;
  error: string | undefined;
  expandedNodes: Set<string>;
}

export class PageTree extends React.Component<IPageTreeProps, IPageTreeState> {
  private dataService: PageDataService | null = null;

  constructor(props: IPageTreeProps) {
    super(props);

    this.state = {
      hierarchy: undefined,
      loading: true,
      error: undefined,
      expandedNodes: new Set(),
    };
  }

  /**
   * Load page hierarchy on mount
   */
  public componentDidMount(): void {
    // eslint-disable-next-line no-void
    void this.loadHierarchy();
  }

  /**
   * Reload if props change
   */
  public componentDidUpdate(prevProps: IPageTreeProps): void {
    if (
      prevProps.libraryTitle !== this.props.libraryTitle ||
      prevProps.parentColumnName !== this.props.parentColumnName ||
      prevProps.rootPageName !== this.props.rootPageName
    ) {
      // Reset and reload
      this.setState({ expandedNodes: new Set() });
      // eslint-disable-next-line no-void
      void this.loadHierarchy();
    }
  }

  /**
   * Fetch the page hierarchy from SharePoint
   */
  private loadHierarchy = async (): Promise<void> => {
    this.setState({ loading: true, error: undefined });

    try {
      // Initialize data service with the SPFx web context
      this.dataService = new PageDataService(this.props.sp, this.props.libraryTitle, this.props.parentColumnName);

      // Get hierarchy
      const hierarchy = await this.dataService.getPageHierarchy(this.props.rootPageName);

      if (hierarchy.errors.length > 0) {
        console.warn('Page Hierarchy Warnings:', hierarchy.errors);
      }

      // If expandAllByDefault, pre-expand all root nodes
      let expandedNodes = new Set<string>();
      if (this.props.expandAllByDefault && hierarchy.rootPages.length > 0) {
        // Mark all root nodes for expansion
        expandedNodes = new Set(hierarchy.rootPages.map(node => node.title.toLowerCase()));
      }

      this.setState({ hierarchy, loading: false, expandedNodes });
    } catch (error) {
      console.error('Error loading page hierarchy:', error);
      this.setState({
        loading: false,
        error: `Failed to load pages: ${error}`,
        hierarchy: undefined,
      });
    }
  };

  /**
   * Handle node expand/collapse
   */
  public toggleNodeExpanded = (nodePath: string): void => {
    const { expandedNodes } = this.state;
    const newExpandedNodes = new Set<string>();
    expandedNodes.forEach(node => newExpandedNodes.add(node));

    if (newExpandedNodes.has(nodePath)) {
      newExpandedNodes.delete(nodePath);
    } else {
      newExpandedNodes.add(nodePath);
    }

    this.setState({ expandedNodes: newExpandedNodes });
  };

  /**
   * Handle page click for navigation
   */
  private handlePageClick = (pageUrl: string): void => {
    if (this.props.onPageNavigation) {
      this.props.onPageNavigation(pageUrl);
    } else {
      // Default: navigate in same window
      window.location.href = pageUrl;
    }
  };

  /**
   * Render a single tree node, recursively rendering children
   */
  private renderNode = (node: IPageTreeNode, parentPath: string = ''): React.ReactElement => {
    const { expandedNodes } = this.state;
    const nodePath = `${parentPath}/${node.title}`;
    const isExpanded = expandedNodes.has(nodePath);

    return (
      <TreeNode
        key={node.id}
        node={node}
        isExpanded={isExpanded}
        nodePath={nodePath}
        onToggleExpand={() => this.toggleNodeExpanded(nodePath)}
        onPageClick={this.handlePageClick}
        dataService={this.dataService}
        onRenderChildren={(children: IPageTreeNode[]) => {
          return children.map((child: IPageTreeNode) => this.renderNode(child, nodePath));
        }}
      />
    );
  };

  public render(): React.ReactElement<IPageTreeProps> {
    const { hierarchy, loading, error } = this.state;

    if (loading) {
      return (
        <div className={styles.container}>
          <Spinner size={SpinnerSize.medium} label="Loading page hierarchy..." />
        </div>
      );
    }

    if (error) {
      return (
        <div className={styles.container}>
          <div className={styles.error}>
            <strong>Error:</strong> {error}
          </div>
        </div>
      );
    }

    if (!hierarchy || hierarchy.rootPages.length === 0) {
      return (
        <div className={styles.container}>
          <div className={styles.noPages}>
            No pages found in the selected library.
          </div>
        </div>
      );
    }

    return (
      <div className={styles.container}>
        {hierarchy.errors.length > 0 && (
          <div className={styles.warnings}>
            {hierarchy.errors.map((err, idx) => (
              <div key={idx} className={styles.warning}>
                ⚠️ {err}
              </div>
            ))}
          </div>
        )}
        <div className={styles.tree}>
          {hierarchy.rootPages.map(page => this.renderNode(page))}
        </div>
      </div>
    );
  }
}
