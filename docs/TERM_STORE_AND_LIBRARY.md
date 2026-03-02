# Term Store and Document Library Setup for FREDD

## Document library

- **Library name:** `New Jersey` (default in the web part)
- The web part **gets** (lists/filters) and **posts** (uploads) documents to this library.
- Use the **display title** of the library (e.g. `New Jersey`), not the URL-encoded name.

---

## Term store – details needed for the left navigation tree

The term store API needs **two GUIDs** from your SharePoint term store. The web part uses them to load the hierarchy and build the left navigation tree.

### 1. Term group ID (GUID)

- **What it is:** The ID of the **term group** that contains your term set (e.g. the group that holds “Property/Tenant” or your FREDD taxonomy).
- **Where to get it:**
  1. Go to **SharePoint admin center** → **Term store** (or your site collection’s term store).
  2. In the left tree, select the **term group** (top-level group, e.g. your site collection group or a custom group).
  3. Copy its **ID** (GUID). It may be shown in the UI, in the URL, or via browser dev tools / API.

### 2. Term set ID (GUID)

- **What it is:** The ID of the **term set** that defines the hierarchy for the left tree (e.g. “Property/Tenant” or “Locations”).
- **Where to get it:**
  1. In **Term store**, expand the term group.
  2. Select the **term set** you use for filtering (the one that has the tree you want: e.g. East Coast → Massachusetts → Landsdowne-26).
  3. Copy its **ID** (GUID).

### How the web part uses them

- **API used:** SharePoint term store (PnP `sp.termStore`).
- **Calls:**  
  `sp.termStore.groups.getById(termGroupId).sets.getById(termSetId).getAllChildrenAsOrderedTree()`
- **Result:** Recursive tree of terms (id, label, path, children) used to render the left navigation and to build the path filter (e.g. `East Coast:Massachusetts:Landsdowne-26`) for the document library.

### If you don’t have the GUIDs handy

- **Term store admin:** Use “Manage” on the group/set; some UIs show the ID.
- **Browser:** Open term store, inspect network tab when loading the term set; the REST response or URL often contains the GUIDs.
- **PowerShell / PnP:** You can also resolve group/set by name and then read their IDs from the term store API.

---

## Summary

| Setting                         | Example / value        | Where it’s used                          |
|---------------------------------|------------------------|------------------------------------------|
| Document library title          | `New Jersey`           | Get documents, upload documents          |
| Metadata path column (internal) | e.g. `MetadataNavigation` | Filter list items, set value on upload |
| Term group ID                   | GUID, e.g. `338666a8-…` | Load term store tree                     |
| Term set ID                     | GUID, e.g. `338666a8-…` | Load term set hierarchy for left tree   |

All of these are configured in the **web part property pane** after you add the FREDD web part to a page.
