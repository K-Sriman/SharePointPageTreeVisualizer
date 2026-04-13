import * as React from 'react';
import styles from './SharePointPageTreeVisualizer.module.scss';
import type { ISharePointPageTreeVisualizerProps } from './ISharePointPageTreeVisualizerProps';
import { PageTree } from './PageTree';

export default class SharePointPageTreeVisualizer extends React.Component<ISharePointPageTreeVisualizerProps> {
  public render(): React.ReactElement<ISharePointPageTreeVisualizerProps> {
    const {
      sp,
      libraryTitle,
      parentColumnName,
      rootPageName,
      expandAllByDefault,
      isDarkTheme,
      hasTeamsContext
    } = this.props;

    return (
      <section className={`${styles.sharePointPageTreeVisualizer} ${hasTeamsContext ? styles.teams : ''} ${isDarkTheme ? styles.dark : ''}`}>
        <div className={styles.header}>
          <h2>Page Hierarchy</h2>
          {rootPageName && <p className={styles.subtitle}>Starting from: <strong>{rootPageName}</strong></p>}
        </div>
        <nav>
        <div className={styles.content}>
          <PageTree
            sp={sp}
            libraryTitle={libraryTitle}
            parentColumnName={parentColumnName}
            rootPageName={rootPageName}
            expandAllByDefault={expandAllByDefault}
          />
        </div>
        </nav>
      </section>
    );
  }
}
