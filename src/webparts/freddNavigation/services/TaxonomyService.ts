/**
 * Term store (taxonomy) API for FREDD left navigation tree.
 * Uses @pnp/sp taxonomy - ensure sp.setup(context) is called in the web part.
 */

import { sp } from "@pnp/sp";
import "@pnp/sp/taxonomy";
import type { IOrderedTermInfo } from "@pnp/sp/taxonomy";

export interface ITreeNode {
  id: string;
  label: string;
  path: string;   // full path from root for filtering, e.g. "East Coast:Massachusetts:Landsdowne-26"
  children: ITreeNode[];
  term?: IOrderedTermInfo;
}

const cache: { key: string; data: ITreeNode[]; expiry: number } = { key: '', data: [], expiry: 0 };
const CACHE_MS = 30 * 60 * 1000;

function getDefaultLabel(term: IOrderedTermInfo): string {
  if (term.defaultLabel) return term.defaultLabel;
  if (term.labels && term.labels.length > 0) {
    for (let i = 0; i < term.labels.length; i++) {
      if (term.labels[i].isDefault) return term.labels[i].name;
    }
    return term.labels[0].name;
  }
  return term.id;
}


function orderedTermToNode(term: IOrderedTermInfo, parentPath: string): ITreeNode {
  const segment = getDefaultLabel(term);
  const path = parentPath ? parentPath + ':' + segment : segment;
  const node: ITreeNode = {
    id: term.id,
    label: segment,
    path,
    children: (term.children || []).map((c: IOrderedTermInfo) => orderedTermToNode(c, path)),
    term: term
  };
  return node;
}

export async function getTermSetTree(
  termGroupId: string,
  termSetId: string,
  useCache: boolean = true,
  rootTermId?: string
): Promise<ITreeNode[]> {
  const cacheKey = termGroupId + '_' + termSetId;
  let fullData: ITreeNode[];

  if (useCache && cache.key === cacheKey && Date.now() < cache.expiry) {
    fullData = cache.data;
  } else {
    const tree = await sp.termStore
      .groups.getById(termGroupId)
      .sets.getById(termSetId)
      .getAllChildrenAsOrderedTree();
    fullData = (tree || []).map((t: IOrderedTermInfo) => orderedTermToNode(t, ''));

    const next = { key: cacheKey, data: fullData, expiry: Date.now() + CACHE_MS };
    cache.key = next.key;
    cache.data = next.data;
    cache.expiry = next.expiry;
  }

  if (rootTermId) {
    const rootNode = findNodeById(fullData, rootTermId);
    return rootNode ? rootNode.children : fullData;
  }

  return fullData;
}

/**
 * Find a tree node by its path (e.g. for upload: get term id and label).
 */
export function findNodeByPath(nodes: ITreeNode[], path: string): ITreeNode | undefined {
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.path === path) return n;
    const found = findNodeByPath(n.children, path);
    if (found) return found;
  }
  return undefined;
}

/**
 * Find a tree node by its term GUID.
 */
export function findNodeById(nodes: ITreeNode[], id: string): ITreeNode | undefined {
  const lower = id.toLowerCase();
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.id.toLowerCase() === lower) return n;
    const found = findNodeById(n.children, id);
    if (found) return found;
  }
  return undefined;
}
