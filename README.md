# Request Tracker

A full-page single-page app (SPA) for SharePoint Online, built as an SPFx web part. Users submit requests. Members of a triage group move them through a fixed workflow and close them with resolution notes. Data lives in a SharePoint list, and the app runs entirely in the browser under the signed-in user's permissions. There is no backend.

```
New ──> In Review ──> In Progress ──> Resolved
 │          │
 └──────────┴──> Rejected
```

## Stack

![SPFx](https://img.shields.io/badge/SPFx-1.24.2-green.svg)
![React](https://img.shields.io/badge/React-18.3.1-blue.svg)
![PnPjs](https://img.shields.io/badge/PnPjs-4.23.0-blue.svg)

| Layer | Technology |
| --- | --- |
| Host | SharePoint Online single part app page (`SharePointFullPage`) |
| UI | React 18.3.1, Fluent UI v8 |
| Routing | React Router 6, `HashRouter` (routes live after `#`, e.g. `Requests.aspx#/item/42`) |
| Data | PnPjs v4 against a SharePoint list |
| Build | Heft toolchain, TypeScript 5.8 |
| Provisioning and deploy | PnP PowerShell |

## Features

- **List view.** Filters for status, category and "my requests only", debounced title search, and paging with Load more.
- **Detail view.** Status buttons come from a single transition map, and resolution notes are required to resolve or reject a request.
- **One form for create and edit.** It validates input, saves due dates as date-only values that don't shift across time zones, and lets triagers assign a request to a member of the triage group.
- **Concurrency check.** A save is refused if someone else changed the item since it was loaded, so users don't silently overwrite each other.
- **Role-aware UI.** Requesters see their own requests by default and can edit a request only while it is `New`. Triagers, meaning members of the triage group or site admins, see everything and can act on any request.
- **Large-list safe.** Every filtered column is indexed, and the non-indexed search filter is applied last.

## Project structure

```
request-tracker/
├── config/package-solution.json        Solution ID, version, .sppkg output path
├── scripts/
│   ├── config.sample.ps1               Template for config.local.ps1 (gitignored)
│   ├── Provision-RequestsList.ps1      Creates the list, columns, indexes, triage group
│   └── Deploy-RequestTracker.ps1       Uploads and publishes the .sppkg tenant-wide
└── src/
    ├── models/Request.ts               Types, choice values, status transitions, ConflictError
    ├── services/
    │   ├── pnp.ts                      PnPjs instance bound to the SPFx context
    │   └── RequestService.ts           All SharePoint reads and writes
    └── webparts/requestTracker/
        ├── RequestTrackerWebPart.ts    SPFx entry: initializes PnPjs, mounts React
        ├── RequestTrackerWebPart.manifest.json
        └── components/
            ├── App.tsx                 Loads the current user, context, routes
            ├── AppContext.ts           Shared service, user and triage group
            ├── Shell.tsx               Header and navigation
            ├── common/StatusBadge.tsx
            └── pages/
                ├── RequestListPage.tsx      #/
                ├── RequestDetailPage.tsx    #/item/:id
                └── RequestFormPage.tsx      #/new and #/item/:id/edit
```

Dependencies only point downward: pages call `RequestService`, and only `RequestService` calls SharePoint.

## Prerequisites

- Node.js 22.14+, 24 or 26 (26 LTS recommended for SPFx 1.24)
- A SharePoint Online tenant with a tenant app catalog
- [PnP.PowerShell](https://pnp.github.io/powershell/) and your own Entra app registration for it (used as `$ClientId` in both scripts)
- Permission to create lists and groups on the target site, and to deploy to the app catalog

## Setup

1. **Install**

   ```powershell
   git clone https://github.com/MetaShawn/spfx-request-tracker.git
   cd spfx-request-tracker
   npm install
   ```

2. **Configure the scripts.** Copy `scripts/config.sample.ps1` to `scripts/config.local.ps1` and fill in your tenant URL, site URL and PnP app registration client ID. The file is gitignored and both scripts load it automatically.

3. **Provision the list.** Run `scripts/Provision-RequestsList.ps1`. `$TestRun` defaults to `$true`, so the first run only previews; set `$TestRun = $false` in `config.local.ps1` to make the changes.

4. **Add triagers.** Add people to the **Request Triage** SharePoint group. Site admins count as triagers automatically.

5. **Build**

   ```powershell
   npm run build
   ```

   This writes `sharepoint/solution/request-tracker.sppkg`.

6. **Deploy.** Run `scripts/Deploy-RequestTracker.ps1`. It reads the same `config.local.ps1` and finds the package relative to itself.

7. **Create the app page.** On the site, choose New → Page, select the app page option, and pick **Request Tracker**.

### Local debugging

Set `initialPage` in `config/serve.json` to a page on your dev site, run `npm start`, and load the debug manifests with the [SPFx developer toolbar](https://learn.microsoft.com/sharepoint/dev/spfx/debug-modern-pages). The SharePoint Online workbench was retired on December 1, 2026.

## Configuration

The web part's property pane holds two settings. The defaults match what the provisioning script creates.

| Property | Default | Purpose |
| --- | --- | --- |
| `listTitle` | `Requests` | The list the app reads and writes |
| `triageGroup` | `Request Triage` | The SharePoint group whose members can triage |

### List schema

| Internal name | Type | Notes |
| --- | --- | --- |
| `Title` | Text | Built-in |
| `RequestDescription` | Note | Named this way to avoid a clash with the built-in `Description` field |
| `Category` | Choice | Facilities, IT, HR, Other. Indexed |
| `Priority` | Choice | Low, Normal, High, Urgent. Default: Normal |
| `Status` | Choice | New, In Review, In Progress, Resolved, Rejected. Default: New. Indexed |
| `DueDate` | DateTime | Date only |
| `AssignedTo` | User | Indexed |
| `ResolutionNotes` | Note | Required by the UI to resolve or reject |

The choice values must match the union types in `src/models/Request.ts`. Change them in both places.

## Updating

Bump `version` in `config/package-solution.json`, then run `npm run build` and the deploy script again. Existing app pages pick up the new version automatically.

## Known limitations

- **The triage rules are enforced in the UI only.** By default the list inherits site permissions, so any site member can edit any item directly. To lock it down, break inheritance on the list and set item-level permissions to "edit own items".
- **The concurrency check reads, then writes.** That leaves a small race window between the two calls. Passing the item's ETag to `item.update()` would make the check atomic.
- **Search uses `substringof` on Title.** That filter can't use an index, so on lists over 5,000 items, pair it with an indexed filter.

## Version history

| Version | Date | Comments |
| --- | --- | --- |
| 1.0.0.0 | December 9, 2026 | First complete build: list, detail, form, provisioning and deploy scripts |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

## References

- [Single part app pages in SharePoint Online](https://learn.microsoft.com/sharepoint/dev/spfx/web-parts/single-part-app-pages)
- [Upgrade to React 18 in SPFx 1.24](https://learn.microsoft.com/sharepoint/dev/spfx/react-18-upgrade)
- [PnPjs documentation](https://pnp.github.io/pnpjs/)
- [PnP PowerShell](https://pnp.github.io/powershell/)
- [Heft documentation](https://heft.rushstack.io/)
