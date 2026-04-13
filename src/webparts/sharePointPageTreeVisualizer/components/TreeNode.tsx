import * as React from 'react';
import { IPageTreeNode } from '../models/IPageItem';
import { PageDataService } from '../services/PageDataService';
import styles from './TreeNode.module.scss';
import { IconButton, Spinner, SpinnerSize } from '@fluentui/react';

export interface ITreeNodeProps {
  node: IPageTreeNode;
  isExpanded: boolean;
  nodePath: string;
  onToggleExpand: () => void;
  onPageClick: (pageUrl: string) => void;
  // eslint-disable-next-line @rushstack/no-new-null
  dataService: PageDataService | null;
  onRenderChildren: (children: IPageTreeNode[]) => React.ReactElement[];
}

export interface ITreeNodeState {
  children: IPageTreeNode[];
  childrenLoading: boolean;
  childrenError?: string;
}

export class TreeNode extends React.Component<ITreeNodeProps, ITreeNodeState> {
  constructor(props: ITreeNodeProps) {
    super(props);

    this.state = {
      children: [],
      childrenLoading: false,
    };
  }

  /**
   * Load children when node is expanded (lazy loading)
   */
  public componentDidUpdate(prevProps: ITreeNodeProps): void {
    if (this.props.isExpanded && !prevProps.isExpanded && this.state.children.length === 0) {
      // eslint-disable-next-line no-void
      void this.loadChildren();
    }
  }

  /**
   * Fetch children pages from the data service
   */
  private loadChildren = async (): Promise<void> => {
    if (!this.props.dataService) {
      return;
    }

    this.setState({ childrenLoading: true, childrenError: undefined });

    try {
      const childPages = await this.props.dataService.expandNode(this.props.node);
      this.setState({
        children: childPages,
        childrenLoading: false,
      });
    } catch (error) {
      console.error(`Error loading children for ${this.props.node.title}:`, error);
      this.setState({
        childrenLoading: false,
        childrenError: `Failed to load children: ${error}`,
      });
    }
  };

  /**
   * Handle click on page title to navigate in new tab
   */
  private handlePageClick = (e: React.MouseEvent): void => {
    e.preventDefault();
    e.stopPropagation();

    const pageUrl = this.props.node.serverRelativeUrl;
    if (pageUrl) {
      // Open page in new tab
      window.open(pageUrl, '_blank');
      // Also call the callback if provided
      this.props.onPageClick(pageUrl);
    }
  };

  /**
   * Handle expand/collapse toggle
   */
  private handleToggleClick = (): void => {
    this.props.onToggleExpand();
  };

  public render(): React.ReactElement<ITreeNodeProps> {
    const { node, isExpanded } = this.props;
    const { children, childrenLoading, childrenError } = this.state;
    const hasChildren = node.hasChildren || children.length > 0;

    return (
      <div className={styles.nodeContainer}>
        <div className={styles.nodeRow} style={{ paddingLeft: `${node.level * 20}px` }}>
          {/* Expand/Collapse Button */}
          {hasChildren ? (
            <IconButton
              className={styles.expandButton}
              onClick={this.handleToggleClick}
              iconProps={{ iconName: isExpanded ? 'ChevronDown' : 'ChevronRight' }}
              title={isExpanded ? 'Collapse' : 'Expand'}
              ariaLabel={isExpanded ? 'Collapse' : 'Expand'}
            />
          ) : (
            <span className={styles.spacer} />
          )}

          {/* Page Title - Clickable */}
          <button
            className={styles.pageTitle}
            onClick={this.handlePageClick}
            title={`Navigate to ${node.title}`}
          >
            {node.title}
          </button>
        </div>

        {/* Children Container */}
        {isExpanded && hasChildren && (
          <div className={styles.childrenContainer}>
            {childrenLoading ? (
              <div className={styles.loading}>
                <Spinner size={SpinnerSize.small} />
                <span>Loading...</span>
              </div>
            ) : childrenError ? (
              <div className={styles.error}>{childrenError}</div>
            ) : (
              this.props.onRenderChildren(children)
            )}
          </div>
        )}
      </div>
    );
  }
}
