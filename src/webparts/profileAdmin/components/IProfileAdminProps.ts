import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IProfileAdminProps {
  context: WebPartContext;
  userName: string;
  userEmail: string;
}
