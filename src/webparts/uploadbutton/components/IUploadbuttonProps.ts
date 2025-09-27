import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IFileUploadProps {
  context: WebPartContext;   // SPFx context
  listName: string;          // Target library or list name
  digest?: string;           // Request digest (optional)
}
