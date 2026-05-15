import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  IPropertyPaneDropdownOption,
  PropertyPaneButton,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'GroupManagementWebPartStrings';
import GroupManagement from './components/GroupManagement';
import { IGroupManagementProps } from './components/IGroupManagementProps';
import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import { createSharePointService, SharePointService } from './services/SharePointService';
import ConfigurePrompt from './components/ConfigurePrompt';

export interface IGroupManagementWebPartProps {
  description: string;
  groupsList: any[];
}

export default class GroupManagementWebPart extends BaseClientSideWebPart<IGroupManagementWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _groupsListOptions: IPropertyPaneDropdownOption[] = [];
  private _groupsList: any[] = []
  private _sharepointService: SharePointService | undefined;

  public render(): void {
    //Check for the groups
    if (this.properties.groupsList.length == 0) {
      // Only show the configure prompt when in edit mode and there are no groups
      if (this.displayMode === DisplayMode.Edit) {
        const element = React.createElement(ConfigurePrompt, {
          onConfigure: () => { this.context.propertyPane.open(); }
        });

        ReactDom.unmountComponentAtNode(this.domElement);
        ReactDom.render(element, this.domElement);
      } else {
        ReactDom.unmountComponentAtNode(this.domElement);
      }
    }
    else {
      let groupsToDisplay = this._groupsList.length > 0 ? this.properties.groupsList.map((groupOption) => {
        return this._groupsList.find((group) => groupOption == group.Id)
      }) : [];

      const element: React.ReactElement<IGroupManagementProps> = React.createElement(
        GroupManagement,
        {
          context: this.context,
          groupsList: groupsToDisplay,
          description: this.properties.description,
          isDarkTheme: this._isDarkTheme,
          environmentMessage: this._environmentMessage,
          hasTeamsContext: !!this.context.sdks.microsoftTeams,
          userDisplayName: this.context.pageContext.user.displayName
        }
      );

      ReactDom.unmountComponentAtNode(this.domElement);
      ReactDom.render(element, this.domElement);
    }
  }

  protected onInit(): Promise<void> {
    let listPromises = [];
    //Get all sharepoint groups
    this._sharepointService = createSharePointService(this.context);

    listPromises.push(this._sharepointService.listGroups().then((groupsResult: any[]) => {
      groupsResult.forEach((group: any) => {
        this._groupsListOptions.push({
          key: group.Id,
          text: group.Title
        });
      });
      this._groupsList = groupsResult;
    }));

    listPromises.push(this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    }));

    return Promise.all(listPromises).then((results) => {
      console.log(results);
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
          groups: [
            {
              groupFields: [
                PropertyFieldMultiSelect('groupsList', {
                  key: 'groupsList',
                  label: "Groups to manage",
                  options: this._groupsListOptions,
                  selectedKeys: this.properties.groupsList
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
