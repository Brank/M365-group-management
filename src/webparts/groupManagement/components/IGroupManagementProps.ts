import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IGroupManagementProps {
  context: WebPartContext;
  groupsList: string[];
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
