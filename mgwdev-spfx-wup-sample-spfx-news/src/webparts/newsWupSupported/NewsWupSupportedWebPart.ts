import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';

declare global {
  interface Window {
    __WUP: Record<string, unknown>;
  }
}
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPFxSPHttpClient } from 'mgwdev-m365-helpers/lib/dal/http/SPFxSPHttpClient';

import * as strings from 'NewsWupSupportedWebPartStrings';
import NewsWupSupported from './components/NewsWupSupported';
import { INewsWupSupportedProps } from './components/INewsWupSupportedProps';
import { IHttpClient } from 'mgwdev-m365-helpers/';
import { SPContextProvider } from '../../context/SPContext';

export interface INewsWupSupportedWebPartProps {
  description: string;
}

export default class NewsWupSupportedWebPart extends BaseClientSideWebPart<INewsWupSupportedWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _spClient: IHttpClient;

  public render(): void {
    const element: React.ReactElement<INewsWupSupportedProps> = React.createElement(
      NewsWupSupported,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );
    const spContext: React.ReactElement = React.createElement(
      SPContextProvider, {
      spClient: this._spClient,
      siteUrl: this.context.pageContext.web.absoluteUrl
    },
      element
    )
    ReactDom.render(spContext, this.domElement);
  }

  protected async onInit(): Promise<void> {
    this._spClient = new SPFxSPHttpClient(this.context.spHttpClient);
    window.__WUP = window.__WUP || { actions : {}};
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
