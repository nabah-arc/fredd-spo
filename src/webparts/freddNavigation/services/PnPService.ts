/**
 * Basic PnP API calls for SharePoint data.
 * Uses @pnp/sp - ensure sp.setup(context) is called in the web part's onInit.
 */

// Import sp and the chainable API parts we need
import { sp } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/site-users/web";

export interface IWebInfo {
  title: string;
  description: string;
  url: string;
}

export interface IListInfo {
  id: string;
  title: string;
  itemCount?: number;
}

export interface ICurrentUser {
  id: number;
  title: string;
  email?: string;
  loginName?: string;
}

/**
 * Get current web title, description, and URL.
 */
export async function getWebInfo(): Promise<IWebInfo> {
  const web = await sp.web.select("Title", "Description", "Url")();
  return {
    title: web.Title || "",
    description: web.Description || "",
    url: web.Url || ""
  };
}

/**
 * Get lists in the current web (id, title, item count).
 */
export async function getLists(): Promise<IListInfo[]> {
  const lists = await sp.web.lists.select("Id", "Title", "ItemCount").get();
  return lists.map((l: { Id: string; Title: string; ItemCount?: number }) => ({
    id: l.Id,
    title: l.Title,
    itemCount: l.ItemCount
  }));
}

/**
 * Get current user from the web.
 */
export async function getCurrentUser(): Promise<ICurrentUser | undefined> {
  try {
    const user = await sp.web.currentUser();
    return {
      id: user.Id,
      title: user.Title || "",
      email: user.Email,
      loginName: user.LoginName
    };
  } catch {
    return undefined;
  }
}
