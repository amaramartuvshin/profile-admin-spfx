import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IProfileUser {
  Id: number;
  Title: string;
  Email: string;
  JobTitle?: string;
  Department?: string;
  PictureUrl?: string;
}

export interface ITeamMember {
  Id: number;
  Title: string;
  Email: string;
  JobTitle?: string;
}

export interface IDocumentItem {
  Name: string;
  ServerRelativeUrl: string;
  TimeLastModified: string;
  Length: string;
}

export interface IListItem {
  Id: string;
  Title: string;
  ItemCount: number;
  LastItemModifiedDate: string;
  BaseTemplate: number;
}

export interface IDashboardData {
  currentUser: IProfileUser | null;
  teamMembers: ITeamMember[];
  recentDocuments: IDocumentItem[];
  lists: IListItem[];
}

type IRestCollectionResponse<T> = {
  value?: T[];
};

const parseCollection = async <T>(
  response: SPHttpClientResponse,
  label: string
): Promise<T[]> => {
  if (!response.ok) {
    console.error(`${label} REQUEST ERROR:`, response.status, response.statusText);
    return [];
  }

  const json = (await response.json()) as IRestCollectionResponse<T>;
  return Array.isArray(json.value) ? json.value : [];
};

const parseSingle = async <T>(
  response: SPHttpClientResponse,
  label: string
): Promise<T | null> => {
  if (!response.ok) {
    console.error(`${label} REQUEST ERROR:`, response.status, response.statusText);
    return null;
  }

  return (await response.json()) as T;
};

export const getCurrentUserProfile = async (
  context: WebPartContext
): Promise<IProfileUser | null> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/currentuser?$select=Id,Title,Email,JobTitle,Department,PictureUrl`;
  const response = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
  return parseSingle<IProfileUser>(response, 'GET CURRENT USER');
};

export const getTeamMembers = async (
  context: WebPartContext
): Promise<ITeamMember[]> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/siteusers?$select=Id,Title,Email,JobTitle&$filter=PrincipalType eq 1`;
  const response = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
  const users = await parseCollection<ITeamMember>(response, 'GET TEAM MEMBERS');
  return users.filter((user) => user.Email).slice(0, 8);
};

export const getRecentDocuments = async (
  context: WebPartContext
): Promise<IDocumentItem[]> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/GetFolderByServerRelativeUrl('Shared Documents')/Files?$select=Name,ServerRelativeUrl,TimeLastModified,Length`;
  const response = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
  const documents = await parseCollection<IDocumentItem>(response, 'GET RECENT DOCUMENTS');

  return documents
    .sort((left, right) => new Date(right.TimeLastModified).getTime() - new Date(left.TimeLastModified).getTime())
    .slice(0, 6);
};

export const getVisibleLists = async (
  context: WebPartContext
): Promise<IListItem[]> => {
  const url = `${context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Id,Title,ItemCount,LastItemModifiedDate,BaseTemplate,Hidden&$filter=Hidden eq false`;
  const response = await context.spHttpClient.get(url, SPHttpClient.configurations.v1);
  const lists = await parseCollection<IListItem & { Hidden?: boolean }>(response, 'GET LISTS');

  return lists
    .filter((item) => item.Title !== 'Form Templates' && item.Title !== 'Style Library')
    .sort((left, right) => right.ItemCount - left.ItemCount)
    .slice(0, 6);
};

export const getDashboardData = async (
  context: WebPartContext
): Promise<IDashboardData> => {
  const [currentUser, teamMembers, recentDocuments, lists] = await Promise.all([
    getCurrentUserProfile(context),
    getTeamMembers(context),
    getRecentDocuments(context),
    getVisibleLists(context)
  ]);

  return {
    currentUser,
    teamMembers,
    recentDocuments,
    lists
  };
};
