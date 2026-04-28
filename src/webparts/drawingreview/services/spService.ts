import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IComment {
  Id: number;
  Title: string;
  IssueType?: string;
  X: number;
  Y: number;
  Status: string;
  FileUrl?: string;
  AssignedToName?: string;
  AssignedToEmail?: string;
  ResolutionComment?: string;
  ResolvedByName?: string;
  ResolvedByEmail?: string;
}

export interface IUploadedFile {
  Name: string;
  ServerRelativeUrl: string;
  TimeLastModified: string;
  Length: string;
}

export interface IUserOption {
  Id: number;
  Title: string;
  Email: string;
  LoginName: string;
}

export interface IIssueTypeOption {
  Id: number;
  Title: string;
}

type IRestCollectionResponse<T> = {
  value: T[];
};

const parseCollectionResponse = async <T>(
  response: SPHttpClientResponse,
  label: string
): Promise<T[]> => {
  if (!response.ok) {
    console.error(`${label} REQUEST ERROR:`, response.status, response.statusText);
    return [];
  }

  const data = await response.json() as Partial<IRestCollectionResponse<T>>;
  return Array.isArray(data.value) ? data.value : [];
};

export const getComments = async (
  context: WebPartContext
): Promise<IComment[]> => {

  const url = `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('DrawingComments')/items`;

  const response: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1
  );

  return parseCollectionResponse<IComment>(response, 'GET COMMENTS');
};

export const getUploadedFiles = async (
  context: WebPartContext
): Promise<IUploadedFile[]> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/GetFolderByServerRelativeUrl('Shared Documents')/Files?$select=Name,ServerRelativeUrl,TimeLastModified,Length`;

  const response: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1
  );

  return parseCollectionResponse<IUploadedFile>(response, 'GET FILES');
};

export const getSiteUsers = async (
  context: WebPartContext
): Promise<IUserOption[]> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/siteusers?$select=Id,Title,Email,LoginName&$filter=PrincipalType eq 1`;

  const response: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1
  );

  const data = await parseCollectionResponse<IUserOption>(response, 'GET USERS');

  return data.filter((user: IUserOption) => user.Email);
};

export const getIssueTypes = async (
  context: WebPartContext
): Promise<IIssueTypeOption[]> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('IssueType')/items?$select=Id,Title`;

  const response: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1
  );

  return parseCollectionResponse<IIssueTypeOption>(response, 'GET ISSUE TYPES');
};
