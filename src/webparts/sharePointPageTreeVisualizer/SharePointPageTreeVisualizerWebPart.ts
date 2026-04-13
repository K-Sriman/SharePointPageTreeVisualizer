import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneLabel
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

import * as strings from 'SharePointPageTreeVisualizerWebPartStrings';
import SharePointPageTreeVisualizer from './components/SharePointPageTreeVisualizer';
import { ISharePointPageTreeVisualizerProps } from './components/ISharePointPageTreeVisualizerProps';

export interface ISharePointPageTreeVisualizerWebPartProps {
  libraryTitle: string;        // SharePoint list name (e.g., "SitePages")
  parentColumnName: string;    // Column name that stores parent page reference (e.g., "ParentPageTitle")
  rootPageName?: string;       // Optional root page filter
  expandAllByDefault: boolean; // Whether to expand all nodes initially
}

export default class SharePointPageTreeVisualizerWebPart extends BaseClientSideWebPart<ISharePointPageTreeVisualizerWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _sp!: SPFI;

  public render(): void {
    const element: React.ReactElement<ISharePointPageTreeVisualizerProps> = React.createElement(
      SharePointPageTreeVisualizer,
      {
        sp: this._sp,
        libraryTitle: this.properties.libraryTitle || 'SitePages',
        parentColumnName: this.properties.parentColumnName || 'ParentPageTitle',
        rootPageName: this.properties.rootPageName,
        expandAllByDefault: this.properties.expandAllByDefault || false,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    // Initialize PnP/sp for SPFx context
    this._sp = spfi().using(SPFx(this.context));
    
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: 'Configure the Page Hierarchy Web Part'
          },
          groups: [
            {
              groupName: 'Library Settings',
              groupFields: [
                PropertyPaneTextField('libraryTitle', {
                  label: 'Library Name',
                  placeholder: 'e.g., SitePages',
                  value: this.properties.libraryTitle || 'SitePages'
                }),
                PropertyPaneLabel('libraryInfo', {
                  text: 'Note: Ensure your library has a column to establish parent-child relationships.'
                })
              ]
            },
            {
              groupName: 'Hierarchy Options',
              groupFields: [
                PropertyPaneTextField('parentColumnName', {
                  label: 'Parent Column Name',
                  placeholder: 'e.g., ParentPageTitle',
                  value: this.properties.parentColumnName || 'ParentPageTitle'
                }),
                PropertyPaneLabel('parentColumnInfo', {
                  text: 'The column name in your library that stores the parent page reference. This is used to build the hierarchy tree.'
                }),
                PropertyPaneTextField('rootPageName', {
                  label: 'Root Page (Optional)',
                  placeholder: 'Leave empty to show all pages',
                  value: this.properties.rootPageName || ''
                }),
                PropertyPaneLabel('rootPageInfo', {
                  text: 'Filter the tree to start from a specific page. If empty, shows all root-level pages.'
                })
              ]
            },
            {
              groupName: 'Display Options',
              groupFields: [
                PropertyPaneToggle('expandAllByDefault', {
                  label: 'Expand All By Default',
                  checked: this.properties.expandAllByDefault || false,
                  onText: 'Expanded',
                  offText: 'Collapsed'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
