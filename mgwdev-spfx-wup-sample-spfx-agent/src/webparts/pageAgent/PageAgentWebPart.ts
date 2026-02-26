import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'PageAgentWebPartStrings';
import PageAgent from './components/PageAgent';
import { IPageAgentProps } from './components/IPageAgentProps';
import { ISPCustomContext } from '../../model/ISPCustomContext';
import { ScopedContextService } from '../../services/ScopedContextService';
import { teamsDarkTheme, teamsLightTheme, webLightTheme, webDarkTheme, Theme, FluentProviderProps, FluentProvider } from '@fluentui/react-components';
import { AuthenticationContextProvider, GraphContextProvider, SPContextProvider } from 'mgwdev-m365-components';

export interface IPageAgentWebPartProps {
  description: string;
}

export enum AppMode {
  SharePoint, SharePointLocal, Teams, TeamsLocal, Office, OfficeLocal, Outlook, OutlookLocal
}
export default class PageAgentWebPart extends BaseClientSideWebPart<IPageAgentWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private contextInfo: ISPCustomContext;
  private _theme: Theme = webLightTheme;
  private _appMode: AppMode = AppMode.SharePoint;

  public render(): void {
    const theme = this._appMode === AppMode.Teams || this._appMode === AppMode.TeamsLocal ?
      this._isDarkTheme ? teamsDarkTheme : teamsLightTheme :
      this._appMode === AppMode.SharePoint || this._appMode === AppMode.SharePointLocal ?
        this._isDarkTheme ? webDarkTheme : this._theme :
        this._isDarkTheme ? webDarkTheme : webLightTheme;

    const element: React.ReactElement<IPageAgentProps> = React.createElement(
      PageAgent,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    const graphProviderWrapper = React.createElement(GraphContextProvider, {
      graphClient: this.contextInfo.graphClient,
      children: []
    }, element);

    const spProviderWrapper = React.createElement(SPContextProvider, {
      spClient: this.contextInfo.spClient,
      siteUrl: this.context.pageContext.site.absoluteUrl,
      children: []
    }, graphProviderWrapper);

    const authProviderWrapper = React.createElement(AuthenticationContextProvider, {
      authProvider: this.contextInfo.authService,
      children: []
    }, spProviderWrapper);
    const themeProvider: React.ReactElement<FluentProviderProps> = React.createElement(FluentProvider, {
      theme: theme
    }, authProviderWrapper);
    ReactDom.render(authProviderWrapper, this.domElement);
  }

  protected async onInit(): Promise<void> {
    const scopedContextService = this.context.serviceScope.consume(ScopedContextService.serviceKey);
    this.contextInfo = await scopedContextService.getScopedContext(this.context);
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
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
