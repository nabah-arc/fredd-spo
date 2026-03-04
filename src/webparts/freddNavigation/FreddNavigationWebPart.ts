import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneLabel
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'FreddNavigationWebPartStrings';
import { sp } from '@pnp/sp/presets/all';
import FreddNavigation from './app/App';

export interface IFreddNavigationWebPartProps {
  description: string;
  documentLibraryTitle: string;
  termGroupId: string;
  termSetId: string;
  rootTermId: string;
  metadataColumnInternalName: string;
}

export default class FreddNavigationWebPart extends BaseClientSideWebPart<IFreddNavigationWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement = React.createElement(
      FreddNavigation,
      {
        description: this.properties.description,
        documentLibraryTitle: this.properties.documentLibraryTitle ?? 'New Jersey',
        termGroupId: this.properties.termGroupId ?? 'd26fb31f-9b5d-4a0a-9f9f-c57a457ce8c2',
        termSetId: this.properties.termSetId ?? 'fdfec7a9-e12a-4ddf-bc68-c2a3e5c5fa91',
        // rootTermId: this.properties.rootTermId ?? 'cb6dd648-afc4-4a5c-b3ea-9761fea1c7a6',
        
        rootTermId: this.properties.rootTermId ?? 'e4b094a8-9f47-4b74-ba25-ab8ad6b9b665',
        metadataColumnInternalName: this.properties.metadataColumnInternalName ?? 'Managed_x0020_Metadata',
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return super.onInit().then(() => {
      sp.setup({ spfxContext: this.context as unknown as import('@pnp/common').ISPFXContext });
      return this._getEnvironmentMessage();
    }).then(message => {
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
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            },
            {
              groupName: 'FREDD Document Library',
              groupFields: [
                PropertyPaneTextField('documentLibraryTitle', {
                  label: 'Document library title',
                  description: 'Display name of the document library (e.g. New Jersey)'
                }),
                PropertyPaneTextField('metadataColumnInternalName', {
                  label: 'Metadata path column',
                  description: 'Internal name for managed metadata column (e.g. Metadata_x0020_Navigation)'
                })
              ]
            },
            {
              groupName: 'Term store (tree)',
              groupFields: [
                PropertyPaneLabel('', { text: 'From SharePoint admin: Term store → your term group → term set. Copy IDs (GUIDs).' }),
                PropertyPaneTextField('termGroupId', {
                  label: 'Term group ID (GUID)'
                }),
                PropertyPaneTextField('termSetId', {
                  label: 'Term set ID (GUID)'
                }),
                PropertyPaneTextField('rootTermId', {
                  label: 'Root term ID (GUID)',
                  description: 'Display only children of this term. Leave blank to show entire term set.'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
