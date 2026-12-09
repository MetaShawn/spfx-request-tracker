# Request Tracker SPA — Code Walkthrough

Dec 9, 2026

## Overview

Request Tracker is an SPFx 1.24 web part that runs as a full-page SPA on a SharePoint app page. Users submit requests, and members of a triage group move them through a fixed workflow: New → In Review → In Progress → Resolved, with Rejected as an exit. Data lives in a SharePoint list called **Requests**.

The stack is React 18.3.1, Fluent UI v8, React Router 6 (hash routing) and PnPjs v4. No backend, no Azure and no Power Platform: everything runs in the browser under the signed-in user's permissions.

&#91;embedded content: request-tracker architecture · 6 layers\]

Each layer only calls the one below it. Pages never build REST queries and the web part never renders UI, so most changes touch one file.

## Project structure

Of the 36 tracked files, 14 hold the app's own logic. The rest are SPFx generator output you rarely touch.

| File | Layer | Purpose |
| --- | --- | --- |
| `config/package-solution.json` | Packaging | Solution ID, version, `.sppkg` output path. `skipFeatureDeployment: true` makes it available tenant-wide on deploy. |
| `src/webparts/requestTracker/RequestTrackerWebPart.manifest.json` | Packaging | Component ID, `supportedHosts` (enables the app page), default property values. |
| `src/webparts/requestTracker/RequestTrackerWebPart.ts` | Entry | SPFx lifecycle: initializes PnPjs, mounts React 18, defines the property pane. |
| `src/models/Request.ts` | Data | Types, the allowed values, the status state machine, the conflict error. |
| `src/services/pnp.ts` | Data | One PnPjs instance bound to the SPFx context. |
| `src/services/RequestService.ts` | Data | Every SharePoint read and write: paging, mapping, optimistic concurrency, current user. |
| `src/webparts/requestTracker/components/AppContext.ts` | UI | React context carrying the service, the user and the triage group name. |
| `src/webparts/requestTracker/components/App.tsx` | UI | Loads the current user, provides context, defines the hash routes. |
| `src/webparts/requestTracker/components/Shell.tsx` | UI | Header and top navigation around every page. |
| `src/webparts/requestTracker/components/pages/RequestListPage.tsx` | UI | Filterable, paged list of requests. |
| `src/webparts/requestTracker/components/pages/RequestDetailPage.tsx` | UI | One request, plus triage actions. |
| `src/webparts/requestTracker/components/pages/RequestFormPage.tsx` | UI | Create and edit form (shared by `/new` and `/item/:id/edit`). |
| `src/webparts/requestTracker/components/common/StatusBadge.tsx` | UI | Colored status pill. |
| `scripts/Provision-RequestsList.ps1` | Ops | Creates the Requests list, its columns, and the triage group. |
| `scripts/Deploy-RequestTracker.ps1` | Ops | Uploads and deploys the `.sppkg` to the app catalog. |

The folder layout follows the dependency direction: `models` depends on nothing, `services` depends on `models`, and `webparts` depends on both. Nothing in `models` or `services` imports React, so the data layer can be tested or reused without the UI.

## Web part entry and manifest

The web part class is a thin host. It wires PnPjs to the SPFx context once, mounts one React 18 root, and passes in two settings. Everything else lives in React.

### RequestTrackerWebPart.manifest.json

```json
{
  "$schema": "https://developer.microsoft.com/json-schemas/spfx/client-side-web-part-manifest.schema.json",
  "id": "d8aca10a-9468-4beb-9893-c53d4bf3a8e7",
  "alias": "RequestTrackerWebPart",
  "componentType": "WebPart",
  "version": "*",
  "manifestVersion": 2,
  "requiresCustomScript": false,
  "supportedHosts": ["SharePointWebPart", "SharePointFullPage"],
  "supportsThemeVariants": true,
  "preconfiguredEntries": [{
    "groupId": "5c03119e-3074-46fd-976b-c60198311f70",
    "group": { "default": "Advanced" },
    "title": { "default": "Request Tracker" },
    "description": { "default": "Submit and track requests" },
    "officeFabricIconFontName": "Ticket",
    "properties": {
      "listTitle": "Requests",
      "triageGroup": "Request Triage"
    }
  }]
}
```

- **`supportedHosts`** is what makes this an SPA. `SharePointFullPage` puts the web part in the app page picker. `SharePointWebPart` keeps it addable to a normal page too.
- **`requiresCustomScript: false`** lets it run on sites where custom script is blocked, which is the default in SharePoint Online.
- **`preconfiguredEntries.properties`** are the defaults a new instance starts with. They match the names the provisioning script creates.
- **`id`** must never change after deployment. Pages reference the component by this GUID.

### RequestTrackerWebPart.ts

```ts
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import App from './components/App';
import { initSP } from '../../services/pnp';

export interface IRequestTrackerWebPartProps {
  listTitle: string;
  triageGroup: string;
}

export default class RequestTrackerWebPart extends BaseClientSideWebPart<IRequestTrackerWebPartProps> {
  private _root: Root | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    initSP(this.context);
  }

  public render(): void {
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(
      React.createElement(App, {
        listTitle: this.properties.listTitle || 'Requests',
        triageGroup: this.properties.triageGroup || 'Request Triage'
      })
    );
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Request Tracker settings' },
        groups: [{
          groupName: 'Data',
          groupFields: [
            PropertyPaneTextField('listTitle', { label: 'List title' }),
            PropertyPaneTextField('triageGroup', { label: 'Triage SharePoint group' })
          ]
        }]
      }]
    };
  }
}
```

- **`onInit` → `initSP(this.context)`** runs once, before the first render. PnPjs needs the SPFx context to know the site URL and to send authenticated requests. Doing it here means no component ever has to touch `this.context`.
- **`createRoot` is created once and reused.** SPFx calls `render()` again whenever a property changes. Calling `createRoot` each time would create duplicate roots, which React 18 warns about. This is the React 18 pattern from the SPFx 1.24 upgrade guide.
- **`onDispose` → `root.unmount()`** runs when SharePoint's in-page navigation moves away from the page. Without it, effects and timers keep running after the page is gone.
- **`|| 'Requests'` fallbacks** cover the case where someone clears a property pane field.
- **The property pane** is the only configuration surface. On an app page it is reached through the page's edit-web-part option. The page layout itself can't be edited.

## Data layer

Three files own all SharePoint access. Components never see raw REST field names like `RequestDescription` or `AuthorId`. They only see the clean `IRequest` shape.

### src/models/Request.ts

```ts
export type RequestStatus = 'New' | 'In Review' | 'In Progress' | 'Resolved' | 'Rejected';
export type RequestPriority = 'Low' | 'Normal' | 'High' | 'Urgent';
export type RequestCategory = 'Facilities' | 'IT' | 'HR' | 'Other';

export const STATUSES: RequestStatus[] = ['New', 'In Review', 'In Progress', 'Resolved', 'Rejected'];
export const PRIORITIES: RequestPriority[] = ['Low', 'Normal', 'High', 'Urgent'];
export const CATEGORIES: RequestCategory[] = ['Facilities', 'IT', 'HR', 'Other'];

/** Which status a triager may move a request to next. */
export const TRANSITIONS: Record<RequestStatus, RequestStatus[]> = {
  'New': ['In Review', 'Rejected'],
  'In Review': ['In Progress', 'Rejected'],
  'In Progress': ['Resolved'],
  'Resolved': [],
  'Rejected': []
};

export interface IPerson { id: number; title: string; email: string; }

export interface IRequest {
  id: number;
  title: string;
  description: string;
  category: RequestCategory;
  priority: RequestPriority;
  status: RequestStatus;
  dueDate?: string;          // ISO
  assignedTo?: IPerson;
  resolutionNotes?: string;
  createdBy: IPerson;
  created: string;
  modified: string;          // used for the overwrite check
}

export interface IRequestInput {
  title?: string;
  description?: string;
  category?: RequestCategory;
  priority?: RequestPriority;
  status?: RequestStatus;
  dueDate?: string | null;
  assignedToId?: number | null;
  resolutionNotes?: string;
}

export interface IRequestQuery {
  status?: RequestStatus;
  category?: RequestCategory;
  mineOnly?: boolean;
  search?: string;
}

export interface ICurrentUser extends IPerson { isTriager: boolean; }

export class ConflictError extends Error {
  constructor() {
    super('This request was changed by someone else. Reload and try again.');
    Object.setPrototypeOf(this, ConflictError.prototype);
  }
}
```

- **String-literal union types** mirror the Choice column values exactly. A typo like `'Inreview'` fails at compile time, not at the REST call.
- **`TRANSITIONS` is the workflow.** The detail page reads it to decide which buttons to show. Changing the process means editing this one map. `Resolved` and `Rejected` map to empty arrays, so they are terminal.
- **`IRequestInput` fields are all optional.** An update sends only the fields that changed. `null` means "clear this value" and `undefined` means "leave it alone".
- **`Object.setPrototypeOf` in `ConflictError`** is a TypeScript quirk. When the build targets ES5, subclasses of `Error` lose their prototype, and `instanceof ConflictError` would return false without this line.

### src/services/pnp.ts

```ts
import { spfi, SPFI, SPFx } from '@pnp/sp';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/site-users/web';
import '@pnp/sp/site-groups/web';

let _sp: SPFI | undefined;

export const initSP = (context: WebPartContext): SPFI => {
  _sp = spfi().using(SPFx(context));
  return _sp;
};

export const getSP = (): SPFI => {
  if (!_sp) throw new Error('PnPjs not initialised — call initSP in onInit');
  return _sp;
};
```

- **The side-effect imports** (`'@pnp/sp/lists'` and the others) are how PnPjs v4 tree-shakes. Each one adds methods to the `sp` object. Forget `'@pnp/sp/site-groups/web'` and `sp.web.siteGroups` is `undefined` at runtime, even though TypeScript may not complain.
- **`SPFx(context)`** supplies the site URL and request digest. It is why no fetch call in the app handles authentication.
- **Module-level singleton.** `getSP()` throws a clear message if something calls it before `onInit`, instead of failing later with an obscure null error.

### src/services/RequestService.ts

```ts
import { getSP } from './pnp';
import {
  IRequest, IRequestInput, IRequestQuery, ICurrentUser, IPerson, ConflictError
} from '../models/Request';

export const PAGE_SIZE = 30;

const SELECT = [
  'Id', 'Title', 'RequestDescription', 'Category', 'Priority', 'Status', 'DueDate',
  'ResolutionNotes', 'Created', 'Modified',
  'AssignedTo/Id', 'AssignedTo/Title', 'AssignedTo/EMail',
  'Author/Id', 'Author/Title', 'Author/EMail'
];
const EXPAND = ['AssignedTo', 'Author'];

interface IRawPerson { Id: number; Title: string; EMail: string; }
interface IRawItem {
  Id: number; Title: string; RequestDescription: string | null;
  Category: IRequest['category']; Priority: IRequest['priority']; Status: IRequest['status'];
  DueDate: string | null; ResolutionNotes: string | null;
  Created: string; Modified: string;
  AssignedTo?: IRawPerson; Author: IRawPerson;
}

const toPerson = (p?: IRawPerson): IPerson | undefined =>
  p && p.Id ? { id: p.Id, title: p.Title, email: p.EMail } : undefined;

const toRequest = (r: IRawItem): IRequest => ({
  id: r.Id,
  title: r.Title,
  description: r.RequestDescription ?? '',
  category: r.Category,
  priority: r.Priority,
  status: r.Status,
  dueDate: r.DueDate ?? undefined,
  assignedTo: toPerson(r.AssignedTo),
  resolutionNotes: r.ResolutionNotes ?? undefined,
  createdBy: toPerson(r.Author) as IPerson,
  created: r.Created,
  modified: r.Modified
});

/** OData string literal escaping: ' becomes '' */
const esc = (v: string): string => v.replace(/'/g, "''");

const toFields = (i: IRequestInput): Record<string, unknown> => {
  const f: Record<string, unknown> = {};
  if (i.title !== undefined) f.Title = i.title;
  if (i.description !== undefined) f.RequestDescription = i.description;
  if (i.category !== undefined) f.Category = i.category;
  if (i.priority !== undefined) f.Priority = i.priority;
  if (i.status !== undefined) f.Status = i.status;
  if (i.dueDate !== undefined) f.DueDate = i.dueDate;
  if (i.assignedToId !== undefined) f.AssignedToId = i.assignedToId;   // user field = <Name>Id
  if (i.resolutionNotes !== undefined) f.ResolutionNotes = i.resolutionNotes;
  return f;
};

export class RequestService {
  constructor(private readonly listTitle: string) {}

  private get list() {
    return getSP().web.lists.getByTitle(this.listTitle);
  }

  /** Pages of results. Indexed filters go first so large lists stay under the view threshold. */
  public async *pages(q: IRequestQuery, currentUserId: number): AsyncGenerator<IRequest[]> {
    const filters: string[] = [];
    if (q.status) filters.push(`Status eq '${esc(q.status)}'`);
    if (q.category) filters.push(`Category eq '${esc(q.category)}'`);
    if (q.mineOnly) filters.push(`AuthorId eq ${currentUserId}`);
    if (q.search) filters.push(`substringof('${esc(q.search)}', Title)`);   // not indexed: keep it last

    let query = this.list.items.select(...SELECT).expand(...EXPAND)
      .orderBy('Modified', false).top(PAGE_SIZE);
    if (filters.length) query = query.filter(filters.join(' and '));

    for await (const page of query) {
      yield (page as IRawItem[]).map(toRequest);
    }
  }

  public async get(id: number): Promise<IRequest> {
    const raw = await this.list.items.getById(id).select(...SELECT).expand(...EXPAND)<IRawItem>();
    return toRequest(raw);
  }

  public async create(input: IRequestInput): Promise<number> {
    // PnPjs v4: add() resolves to the new item's properties (v3 wrapped them in .data)
    const created = await this.list.items.add(toFields(input));
    return created.Id;
  }

  /** Refuses to write if the item changed since it was loaded. */
  public async update(id: number, input: IRequestInput, loadedModified: string): Promise<void> {
    const item = this.list.items.getById(id);
    const current = await item.select('Modified')<{ Modified: string }>();
    if (current.Modified !== loadedModified) throw new ConflictError();
    await item.update(toFields(input));
  }

  public async getCurrentUser(triageGroup: string): Promise<ICurrentUser> {
    const sp = getSP();
    const [me, groups] = await Promise.all([
      sp.web.currentUser(),
      sp.web.currentUser.groups()
    ]);
    return {
      id: me.Id, title: me.Title, email: me.Email,
      isTriager: me.IsSiteAdmin || groups.some(g => g.Title === triageGroup)
    };
  }

  public async getTriagers(triageGroup: string): Promise<IPerson[]> {
    const users = await getSP().web.siteGroups.getByName(triageGroup).users();
    return users.map(u => ({ id: u.Id, title: u.Title, email: u.Email }));
  }
}
```

- **`SELECT` + `EXPAND` for person fields.** A Person column returns only an ID unless you expand it and select its sub-fields. Note the REST spelling `EMail` on the expanded lookup, but `Email` on `currentUser()`. That inconsistency is SharePoint's, not a typo.
- **`toRequest` / `toFields` are the translation boundary.** The column is named `RequestDescription` because `Description` collides with a built-in field name. Only this file knows that.
- **`AssignedToId` on write.** To set a Person column through REST, you write the numeric user ID to `<InternalName>Id`. Writing to `AssignedTo` directly fails.
- **`esc()`** doubles single quotes. Without it, a search for `O'Brien` breaks the OData `$filter` string.
- **`async *pages` is an async generator.** `for await (const page of query)` uses PnPjs v4's built-in paging, which follows `@odata.nextLink`. The list page pulls one page per `next()` call, so "Load more" fetches exactly one more page.
- **Filter order and the 5,000-item threshold.** `Status`, `Category` and `AuthorId` should be indexed columns (the provisioning script handles this). `substringof` can't use an index, so it goes last. Above 5,000 items, a search with no indexed filter in front of it can be throttled.
- **`update()` is optimistic concurrency.** It re-reads `Modified` and refuses to write if someone else saved first. Users get a clear "reload and try again" instead of silently overwriting each other. Two requests leave a small race window between the check and the write. Worth verifying: PnPjs's `item.update(fields, eTag)` overload with the item's `odata.etag` would make SharePoint do the check atomically.
- **`isTriager` is a UI hint, not security.** It hides buttons. Real enforcement comes from the list's permissions. A non-triager who calls the REST API directly can do whatever the list's permissions allow.

## App shell, context and routing

`App.tsx` is the SPA's real entry point. It loads who the user is, shares the service and user through context, and maps hash URLs to pages.

### AppContext.ts

```ts
import * as React from 'react';
import { RequestService } from '../../../services/RequestService';
import { ICurrentUser } from '../../../models/Request';

export interface IAppContext {
  service: RequestService;
  user: ICurrentUser;
  triageGroup: string;
}

export const AppContext = React.createContext<IAppContext | undefined>(undefined);

export const useApp = (): IAppContext => {
  const ctx = React.useContext(AppContext);
  if (!ctx) throw new Error('useApp must be used inside <AppContext.Provider>');
  return ctx;
};

export const errorText = (e: unknown): string =>
  e instanceof Error ? e.message : String(e);
```

- **Context instead of prop drilling.** Every page needs the service and the user. Without context, `App` would pass them through `Shell` into each route.
- **`useApp()` throws when there's no provider.** That turns `user` from `ICurrentUser | undefined` into a guaranteed value, so pages never need null checks.
- **`errorText`** normalizes anything thrown. PnPjs throws `Error` objects, but a `catch` can receive anything.

### App.tsx

```tsx
import * as React from 'react';
import { HashRouter, Routes, Route, Navigate } from 'react-router-dom';
import { Spinner, MessageBar, MessageBarType } from '@fluentui/react';
import { RequestService } from '../../../services/RequestService';
import { ICurrentUser } from '../../../models/Request';
import { AppContext, errorText } from './AppContext';
import Shell from './Shell';
import RequestListPage from './pages/RequestListPage';
import RequestDetailPage from './pages/RequestDetailPage';
import RequestFormPage from './pages/RequestFormPage';

export interface IAppProps { listTitle: string; triageGroup: string; }

export default function App({ listTitle, triageGroup }: IAppProps): JSX.Element {
  const service = React.useMemo(() => new RequestService(listTitle), [listTitle]);
  const [user, setUser] = React.useState<ICurrentUser>();
  const [error, setError] = React.useState<string>();

  React.useEffect(() => {
    let live = true;
    service.getCurrentUser(triageGroup)
      .then(u => { if (live) setUser(u); })
      .catch(e => { if (live) setError(errorText(e)); });
    return () => { live = false; };
  }, [service, triageGroup]);

  if (error) return <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>;
  if (!user) return <Spinner label="Loading…" />;

  return (
    <AppContext.Provider value={{ service, user, triageGroup }}>
      <HashRouter>
        <Shell>
          <Routes>
            <Route path="/" element={<RequestListPage />} />
            <Route path="/new" element={<RequestFormPage />} />
            <Route path="/item/:id" element={<RequestDetailPage />} />
            <Route path="/item/:id/edit" element={<RequestFormPage />} />
            <Route path="*" element={<Navigate to="/" replace />} />
          </Routes>
        </Shell>
      </HashRouter>
    </AppContext.Provider>
  );
}
```

- **`HashRouter`, not `BrowserRouter`.** SharePoint owns the path (`/sites/x/SitePages/Requests.aspx`). Routes live after the `#`, as in `Requests.aspx#/item/42`. The browser never sends the hash to the server, so a refresh or a shared link always loads the same `.aspx` and React Router picks the route from the hash.
- **`useMemo` on the service** keeps one `RequestService` instance per list title. A new instance on every render would change the `load` callbacks in the pages and make them refetch endlessly.
- **The `live` flag** stops a late response from calling `setUser` after the component unmounts. It's the standard guard for a promise inside `useEffect`.
- **The user loads before any route renders.** Pages can assume `user` exists, and the triage-only UI never flickers in for a moment.
- **The `*` route** sends unknown hashes back to the list, rather than showing a blank page.

### Shell.tsx

```tsx
import * as React from 'react';
import { useNavigate, useLocation } from 'react-router-dom';
import { Stack, Text, PrimaryButton, DefaultButton } from '@fluentui/react';
import { useApp } from './AppContext';

export default function Shell({ children }: { children: React.ReactNode }): JSX.Element {
  const navigate = useNavigate();
  const { pathname } = useLocation();
  const { user } = useApp();

  return (
    <Stack tokens={{ childrenGap: 16 }} styles={{ root: { padding: '8px 0', maxWidth: 1200 } }}>
      <Stack horizontal verticalAlign="center" horizontalAlign="space-between" wrap>
        <Stack>
          <Text variant="xLarge" as="h1">Request Tracker</Text>
          <Text variant="small">{user.title}{user.isTriager ? ' · Triage' : ''}</Text>
        </Stack>
        <Stack horizontal tokens={{ childrenGap: 8 }}>
          <DefaultButton text="All requests" disabled={pathname === '/'} onClick={() => navigate('/')} />
          <PrimaryButton text="New request" iconProps={{ iconName: 'Add' }} onClick={() => navigate('/new')} />
        </Stack>
      </Stack>
      <main>{children}</main>
    </Stack>
  );
}
```

- **Shell sits inside the router**, which is why it can call `useNavigate` and `useLocation`. Moved above `<HashRouter>`, those hooks would throw.
- **`navigate('/new')`** changes only the hash. No page reload happens, so SharePoint's chrome stays put and the app keeps its state.
- **`pathname`** here is the hash path (`/`), not the browser's real path. `HashRouter` translates it.

## Pages and components

Each route is one page component. All three pages follow the same pattern: get the service and user from `useApp()`, load data in an effect, and render a spinner, an error bar, or the content.

### common/StatusBadge.tsx

```tsx
import * as React from 'react';
import { Text, useTheme } from '@fluentui/react';
import { RequestStatus } from '../../../../models/Request';

export default function StatusBadge({ status }: { status: RequestStatus }): JSX.Element {
  const { palette, semanticColors } = useTheme();
  const color: Record<RequestStatus, string> = {
    'New': palette.themePrimary,
    'In Review': palette.orange,
    'In Progress': palette.blue,
    'Resolved': palette.green,
    'Rejected': semanticColors.errorText
  };
  return (
    <Text variant="small" styles={{ root: {
      border: `1px solid ${color[status]}`, color: color[status],
      borderRadius: 12, padding: '2px 8px', whiteSpace: 'nowrap'
    } }}>{status}</Text>
  );
}
```

- **`useTheme()`** pulls colors from the site's theme, so the badge follows the site's branding and dark sections instead of using hard-coded hex values.
- **`Record<RequestStatus, string>`** forces a color for every status. Add a status to the union type and this file won't compile until it gets a color.

### pages/RequestListPage.tsx

```tsx
import * as React from 'react';
import { useNavigate } from 'react-router-dom';
import {
  Stack, Dropdown, IDropdownOption, Toggle, SearchBox, DetailsList, IColumn,
  SelectionMode, DefaultButton, Spinner, MessageBar, MessageBarType, Link
} from '@fluentui/react';
import { useApp, errorText } from '../AppContext';
import StatusBadge from '../common/StatusBadge';
import { PAGE_SIZE } from '../../../../services/RequestService';
import {
  IRequest, IRequestQuery, STATUSES, CATEGORIES, RequestStatus, RequestCategory
} from '../../../../models/Request';

const ALL = '__all';
const opts = (values: string[]): IDropdownOption[] =>
  [{ key: ALL, text: 'All' }, ...values.map(v => ({ key: v, text: v }))];

export default function RequestListPage(): JSX.Element {
  const { service, user } = useApp();
  const navigate = useNavigate();

  const [query, setQuery] = React.useState<IRequestQuery>({ mineOnly: !user.isTriager });
  const [search, setSearch] = React.useState('');
  const [items, setItems] = React.useState<IRequest[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [hasMore, setHasMore] = React.useState(false);
  const [error, setError] = React.useState<string>();

  const pager = React.useRef<AsyncGenerator<IRequest[]>>();
  const runId = React.useRef(0);   // bumps on every filter change; stale responses are ignored

  // Debounce typing: only push search into the query after 350 ms of quiet
  React.useEffect(() => {
    const t = window.setTimeout(
      () => setQuery(q => ({ ...q, search: search.trim() || undefined })), 350);
    return () => window.clearTimeout(t);
  }, [search]);

  const load = React.useCallback(async (reset: boolean): Promise<void> => {
    if (reset) {
      runId.current += 1;
      pager.current = service.pages(query, user.id);
      setItems([]);
    }
    const myRun = runId.current;
    setLoading(true);
    setError(undefined);
    try {
      const r = await pager.current!.next();
      if (myRun !== runId.current) return;                // filters changed meanwhile
      const page = r.done ? [] : r.value;
      setItems(prev => (reset ? page : [...prev, ...page]));
      setHasMore(!r.done && page.length === PAGE_SIZE);
    } catch (e) {
      if (myRun === runId.current) setError(errorText(e));
    } finally {
      if (myRun === runId.current) setLoading(false);
    }
  }, [service, query, user.id]);

  React.useEffect(() => { load(true).catch(() => undefined); }, [load]);

  const columns: IColumn[] = [
    { key: 'title', name: 'Title', minWidth: 200, isResizable: true,
      onRender: (i: IRequest) => <Link onClick={() => navigate(`/item/${i.id}`)}>{i.title}</Link> },
    { key: 'status', name: 'Status', minWidth: 100, onRender: (i: IRequest) => <StatusBadge status={i.status} /> },
    { key: 'category', name: 'Category', fieldName: 'category', minWidth: 90 },
    { key: 'priority', name: 'Priority', fieldName: 'priority', minWidth: 70 },
    { key: 'assigned', name: 'Assigned to', minWidth: 130, onRender: (i: IRequest) => i.assignedTo?.title ?? '—' },
    { key: 'by', name: 'Requested by', minWidth: 130, onRender: (i: IRequest) => i.createdBy.title },
    { key: 'modified', name: 'Updated', minWidth: 90,
      onRender: (i: IRequest) => new Date(i.modified).toLocaleDateString() }
  ];

  return (
    <Stack tokens={{ childrenGap: 12 }}>
      <Stack horizontal wrap tokens={{ childrenGap: 12 }} verticalAlign="end">
        <SearchBox placeholder="Search titles" value={search} styles={{ root: { width: 240 } }}
          onChange={(_, v) => setSearch(v ?? '')} />
        <Dropdown label="Status" options={opts(STATUSES)} selectedKey={query.status ?? ALL}
          styles={{ root: { width: 150 } }}
          onChange={(_, o) => setQuery(q => ({ ...q, status: o!.key === ALL ? undefined : o!.key as RequestStatus }))} />
        <Dropdown label="Category" options={opts(CATEGORIES)} selectedKey={query.category ?? ALL}
          styles={{ root: { width: 150 } }}
          onChange={(_, o) => setQuery(q => ({ ...q, category: o!.key === ALL ? undefined : o!.key as RequestCategory }))} />
        <Toggle label="My requests only" checked={!!query.mineOnly}
          onChange={(_, c) => setQuery(q => ({ ...q, mineOnly: !!c }))} />
      </Stack>

      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      <DetailsList items={items} columns={columns} selectionMode={SelectionMode.none}
        onItemInvoked={(i: IRequest) => navigate(`/item/${i.id}`)} />

      {loading && <Spinner label="Loading requests…" />}
      {!loading && !error && items.length === 0 &&
        <MessageBar>No requests match these filters.</MessageBar>}
      {!loading && hasMore && <DefaultButton text="Load more" onClick={() => load(false)} />}
    </Stack>
  );
}
```

- **Filter state drives everything.** `query` changes → `load` gets a new identity (its `useCallback` depends on `query`) → the effect calls `load(true)` → a fresh generator starts from page one. No manual "refresh" calls anywhere.
- **`pager` is a `useRef` holding the async generator.** "Load more" calls `load(false)`, which pulls the next page from the same generator. A ref is used because keeping the generator in state would trigger re-renders and recreate it.
- **`runId` handles races.** Change a filter while page 1 is still loading and two requests are in flight. Each load remembers its run number and drops its result if the number has moved on. Without this, a slow old response could overwrite the newer filtered results.
- **Debounced search.** Typing updates `search` immediately, so the box stays responsive. The query only changes after 350 ms without typing, so the app doesn't send a REST call per keystroke.
- **`mineOnly: !user.isTriager`.** Requesters start on their own requests and triagers start on everything. It's a default, not a restriction: the toggle can be turned off.
- **`hasMore` = a full page came back.** A short page means the end. This costs one extra empty fetch when the total is an exact multiple of 30, which is acceptable.

### pages/RequestDetailPage.tsx

```tsx
import * as React from 'react';
import { useParams, useNavigate } from 'react-router-dom';
import {
  Stack, Text, Spinner, MessageBar, MessageBarType, PrimaryButton, DefaultButton, TextField, Label
} from '@fluentui/react';
import { useApp, errorText } from '../AppContext';
import StatusBadge from '../common/StatusBadge';
import { IRequest, RequestStatus, TRANSITIONS, ConflictError } from '../../../../models/Request';

const Field = ({ label, children }: { label: string; children: React.ReactNode }): JSX.Element => (
  <Stack><Label>{label}</Label><Text>{children}</Text></Stack>
);

export default function RequestDetailPage(): JSX.Element {
  const { id } = useParams();
  const navigate = useNavigate();
  const { service, user } = useApp();
  const [item, setItem] = React.useState<IRequest>();
  const [error, setError] = React.useState<string>();
  const [notes, setNotes] = React.useState('');
  const [busy, setBusy] = React.useState(false);

  const reload = React.useCallback(async () => {
    setError(undefined);
    try {
      const r = await service.get(Number(id));
      setItem(r);
      setNotes(r.resolutionNotes ?? '');
    } catch (e) { setError(errorText(e)); }
  }, [service, id]);

  React.useEffect(() => { reload().catch(() => undefined); }, [reload]);

  if (error && !item) return <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>;
  if (!item) return <Spinner label="Loading request…" />;

  const isOwner = item.createdBy.id === user.id;
  const canEdit = user.isTriager || (isOwner && item.status === 'New');
  const nextStatuses = user.isTriager ? TRANSITIONS[item.status] : [];

  const move = async (to: RequestStatus): Promise<void> => {
    if ((to === 'Resolved' || to === 'Rejected') && !notes.trim()) {
      setError('Add resolution notes before resolving or rejecting.');
      return;
    }
    setBusy(true);
    try {
      await service.update(item.id, { status: to, resolutionNotes: notes }, item.modified);
      await reload();
    } catch (e) {
      setError(e instanceof ConflictError ? e.message : errorText(e));
    } finally { setBusy(false); }
  };

  return (
    <Stack tokens={{ childrenGap: 16 }}>
      <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 12 }}>
        <Text variant="xLarge">#{item.id} {item.title}</Text>
        <StatusBadge status={item.status} />
      </Stack>
      {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)}>{error}</MessageBar>}

      <Stack horizontal wrap tokens={{ childrenGap: 32 }}>
        <Field label="Category">{item.category}</Field>
        <Field label="Priority">{item.priority}</Field>
        <Field label="Due">{item.dueDate ? new Date(item.dueDate).toLocaleDateString() : '—'}</Field>
        <Field label="Assigned to">{item.assignedTo?.title ?? 'Unassigned'}</Field>
        <Field label="Requested by">{item.createdBy.title}, {new Date(item.created).toLocaleString()}</Field>
      </Stack>
      <Field label="Description"><span style={{ whiteSpace: 'pre-wrap' }}>{item.description || '—'}</span></Field>

      {user.isTriager && nextStatuses.length > 0 && (
        <Stack tokens={{ childrenGap: 8 }}>
          <TextField label="Resolution notes" multiline rows={3} value={notes} onChange={(_, v) => setNotes(v ?? '')} />
          <Stack horizontal tokens={{ childrenGap: 8 }}>
            {nextStatuses.map(s => (
              <PrimaryButton key={s} text={`Move to ${s}`} disabled={busy} onClick={() => move(s)} />
            ))}
          </Stack>
        </Stack>
      )}
      {!user.isTriager && item.resolutionNotes && <Field label="Resolution notes">{item.resolutionNotes}</Field>}

      <Stack horizontal tokens={{ childrenGap: 8 }}>
        {canEdit && <DefaultButton text="Edit" iconProps={{ iconName: 'Edit' }} onClick={() => navigate(`/item/${item.id}/edit`)} />}
        <DefaultButton text="Back to list" onClick={() => navigate('/')} />
      </Stack>
    </Stack>
  );
}
```

- **`useParams()`** reads `:id` from `#/item/42`. It's a string, hence `Number(id)`.
- **The permission rules sit together** (`isOwner`, `canEdit`, `nextStatuses`). Triagers can always edit. Requesters can edit only their own request, and only while it's still `New`. Only triagers get status buttons.
- **Buttons come from `TRANSITIONS[item.status]`.** The page has no hard-coded workflow, so editing the map in `Request.ts` changes the buttons.
- **Closing a request needs notes.** `Resolved` and `Rejected` are refused client-side until notes are entered, so requesters always see a reason.
- **`item.modified` goes into `update()`**, which is the concurrency check from the data layer. After a successful move, `reload()` fetches the item again, which also refreshes `modified` for the next action.
- **`whiteSpace: 'pre-wrap'`** keeps line breaks the requester typed into the plain-text description.

### pages/RequestFormPage.tsx

```tsx
import * as React from 'react';
import { useParams, useNavigate } from 'react-router-dom';
import {
  Stack, TextField, Dropdown, DatePicker, PrimaryButton, DefaultButton,
  Spinner, MessageBar, MessageBarType, IDropdownOption
} from '@fluentui/react';
import { useApp, errorText } from '../AppContext';
import {
  CATEGORIES, PRIORITIES, IRequestInput, IPerson, RequestCategory, RequestPriority, ConflictError
} from '../../../../models/Request';

interface IFormState {
  title: string; description: string; category?: RequestCategory;
  priority: RequestPriority; dueDate?: Date; assignedToId?: number | null;
}

/** Date-only column: send local noon so time zones can't shift it to the previous day. */
const toDateOnlyIso = (d?: Date): string | null =>
  d ? new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12).toISOString() : null;

export default function RequestFormPage(): JSX.Element {
  const { id } = useParams();
  const isEdit = id !== undefined;
  const navigate = useNavigate();
  const { service, user, triageGroup } = useApp();

  const [form, setForm] = React.useState<IFormState>({ title: '', description: '', priority: 'Normal' });
  const [loadedModified, setLoadedModified] = React.useState<string>();
  const [triagers, setTriagers] = React.useState<IPerson[]>([]);
  const [loading, setLoading] = React.useState(isEdit);
  const [saving, setSaving] = React.useState(false);
  const [submitted, setSubmitted] = React.useState(false);
  const [error, setError] = React.useState<string>();

  React.useEffect(() => {
    if (user.isTriager) service.getTriagers(triageGroup).then(setTriagers).catch(() => undefined);
    if (!isEdit) return;
    service.get(Number(id)).then(r => {
      setForm({
        title: r.title, description: r.description, category: r.category, priority: r.priority,
        dueDate: r.dueDate ? new Date(r.dueDate) : undefined, assignedToId: r.assignedTo?.id ?? null
      });
      setLoadedModified(r.modified);
    }).catch(e => setError(errorText(e))).finally(() => setLoading(false));
  }, [service, id, isEdit, user.isTriager, triageGroup]);

  const titleError = submitted && !form.title.trim() ? 'Title is required' : undefined;
  const categoryError = submitted && !form.category ? 'Pick a category' : undefined;

  const save = async (): Promise<void> => {
    setSubmitted(true);
    if (!form.title.trim() || !form.category) return;
    const input: IRequestInput = {
      title: form.title.trim(), description: form.description, category: form.category,
      priority: form.priority, dueDate: toDateOnlyIso(form.dueDate),
      ...(user.isTriager ? { assignedToId: form.assignedToId ?? null } : {})
    };
    setSaving(true);
    setError(undefined);
    try {
      if (isEdit) {
        await service.update(Number(id), input, loadedModified!);
        navigate(`/item/${id}`);
      } else {
        const newId = await service.create(input);
        navigate(`/item/${newId}`);
      }
    } catch (e) {
      setError(e instanceof ConflictError ? e.message : errorText(e));
    } finally { setSaving(false); }
  };

  if (loading) return <Spinner label="Loading…" />;

  const triagerOptions: IDropdownOption[] =
    [{ key: 0, text: 'Unassigned' }, ...triagers.map(t => ({ key: t.id, text: t.title }))];

  return (
    <Stack tokens={{ childrenGap: 12 }} styles={{ root: { maxWidth: 640 } }}>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <TextField label="Title" required maxLength={255} value={form.title} errorMessage={titleError}
        onChange={(_, v) => setForm(f => ({ ...f, title: v ?? '' }))} />
      <TextField label="Description" multiline rows={5} value={form.description}
        onChange={(_, v) => setForm(f => ({ ...f, description: v ?? '' }))} />
      <Stack horizontal tokens={{ childrenGap: 12 }}>
        <Dropdown label="Category" required placeholder="Select…" errorMessage={categoryError}
          styles={{ root: { width: 200 } }}
          options={CATEGORIES.map(c => ({ key: c, text: c }))} selectedKey={form.category ?? null}
          onChange={(_, o) => setForm(f => ({ ...f, category: o!.key as RequestCategory }))} />
        <Dropdown label="Priority" styles={{ root: { width: 200 } }}
          options={PRIORITIES.map(p => ({ key: p, text: p }))} selectedKey={form.priority}
          onChange={(_, o) => setForm(f => ({ ...f, priority: o!.key as RequestPriority }))} />
      </Stack>
      <DatePicker label="Due date" value={form.dueDate} minDate={isEdit ? undefined : new Date()}
        onSelectDate={d => setForm(f => ({ ...f, dueDate: d ?? undefined }))} />
      {user.isTriager && (
        <Dropdown label="Assigned to" options={triagerOptions} selectedKey={form.assignedToId ?? 0}
          onChange={(_, o) => setForm(f => ({ ...f, assignedToId: o!.key === 0 ? null : Number(o!.key) }))} />
      )}
      <Stack horizontal tokens={{ childrenGap: 8 }}>
        <PrimaryButton text={isEdit ? 'Save changes' : 'Submit request'} disabled={saving} onClick={save} />
        <DefaultButton text="Cancel" disabled={saving} onClick={() => navigate(-1)} />
      </Stack>
    </Stack>
  );
}
```

- **One form, two routes.** `isEdit = id !== undefined`. `/new` has no `:id` and creates. `/item/:id/edit` loads the item and updates. Validation and layout are shared.
- **`submitted` gates error messages.** Errors appear only after the first Submit click, not while the user is still filling in a blank form.
- **`toDateOnlyIso` sets local noon.** A date picked as midnight Dec 10 in Eastern time is 05:00Z, but in UTC+ zones it becomes Dec 9 in UTC. Setting noon keeps the calendar day the same in every time zone. This pairs with the provisioning script's `DisplayFormat = 0` (date-only).
- **Only triagers send `assignedToId`.** The spread `...(user.isTriager ? {...} : {})` leaves the field out for requesters, so editing their own request can't clear an assignment.
- **The triager dropdown uses key `0` for "Unassigned".** SharePoint user IDs start at 1, so 0 can't collide with a real user. It maps back to `null` on change.
- **`minDate` only on create.** Editing an older request with a past due date still opens without the picker rejecting it.
- **`navigate(-1)` on Cancel** goes back in hash history, returning to the detail or list page the user came from.

## Scripts

Two PnP PowerShell scripts set up the SharePoint side and ship the package. Both follow the same layout: a CONFIGURATION block, an interactive connect with your PnP app registration, and a `$TestRun` switch that prints what would happen without changing anything.

### scripts/Provision-RequestsList.ps1

```powershell
#------------------------------------------------------
# CONFIGURATION - update these values before running
# Real values can go in scripts/config.local.ps1 (gitignored);
# anything set there overrides the placeholders below.
#------------------------------------------------------
$SiteURL        = "https://yourtenant.sharepoint.com/sites/yoursite"
$ClientId       = "00000000-0000-0000-0000-000000000000"   # your PnP PowerShell app registration
$ListName       = "Requests"
$TriageGroup    = "Request Triage"
$TestRun        = $true    # Set to $false to execute write operations

$LocalConfig = Join-Path $PSScriptRoot "config.local.ps1"
If (Test-Path $LocalConfig) { . $LocalConfig }

#------------------------------------------------------
# CONNECT
#------------------------------------------------------
Import-Module PnP.PowerShell -ErrorAction Stop
Connect-PnPOnline -Url $SiteURL -Interactive -ClientId $ClientId -ErrorAction Stop

#------------------------------------------------------
# MAIN LOGIC
#------------------------------------------------------
Try {
    If ($TestRun) { Write-Host "TEST RUN - no changes will be made." -ForegroundColor Yellow }

    $Web = Get-PnPWeb -ErrorAction Stop
    Write-Host "Connected to: $($Web.Title) ($SiteURL)" -ForegroundColor Gray

    $Existing = Get-PnPList -Identity $ListName -ErrorAction SilentlyContinue
    If ($Existing) { Write-Host "List '$ListName' already exists - missing fields will be added." -ForegroundColor Yellow }

    $Fields = @(
        @{ Name = "RequestDescription"; Display = "Description";      Type = "Note" },
        @{ Name = "Category";           Display = "Category";         Type = "Choice"; Choices = @("Facilities","IT","HR","Other") },
        @{ Name = "Priority";           Display = "Priority";         Type = "Choice"; Choices = @("Low","Normal","High","Urgent") },
        @{ Name = "Status";             Display = "Status";           Type = "Choice"; Choices = @("New","In Review","In Progress","Resolved","Rejected") },
        @{ Name = "DueDate";            Display = "Due Date";         Type = "DateTime" },
        @{ Name = "AssignedTo";         Display = "Assigned To";      Type = "User" },
        @{ Name = "ResolutionNotes";    Display = "Resolution Notes"; Type = "Note" }
    )
    $Indexes = @("Status","Category","AssignedTo","Author")

    If (-not $TestRun) {
        If (-not $Existing) {
            New-PnPList -Title $ListName -Template GenericList -OnQuickLaunch -ErrorAction Stop | Out-Null
            Write-Host "Created list $ListName" -ForegroundColor Green
        }

        ForEach ($F in $Fields) {
            If (Get-PnPField -List $ListName -Identity $F.Name -ErrorAction SilentlyContinue) {
                Write-Host "Field $($F.Name) already exists" -ForegroundColor Gray
                Continue
            }
            If ($F.Choices) {
                Add-PnPField -List $ListName -InternalName $F.Name -DisplayName $F.Display -Type Choice -Choices $F.Choices -AddToDefaultView -ErrorAction Stop | Out-Null
            } Else {
                Add-PnPField -List $ListName -InternalName $F.Name -DisplayName $F.Display -Type $F.Type -AddToDefaultView -ErrorAction Stop | Out-Null
            }
            Write-Host "Added field $($F.Name)" -ForegroundColor Green
        }

        Set-PnPField -List $ListName -Identity "Priority" -Values @{ DefaultValue = "Normal" } -ErrorAction Stop
        Set-PnPField -List $ListName -Identity "Status"   -Values @{ DefaultValue = "New" }    -ErrorAction Stop
        Set-PnPField -List $ListName -Identity "DueDate"  -Values @{ DisplayFormat = 0 }       -ErrorAction Stop  # 0 = DateOnly
        Write-Host "Set defaults and date-only format" -ForegroundColor Green

        ForEach ($Idx in $Indexes) {
            Set-PnPField -List $ListName -Identity $Idx -Values @{ Indexed = $true } -ErrorAction Stop
            Write-Host "Indexed $Idx" -ForegroundColor Green
        }

        If (-not (Get-PnPGroup -Identity $TriageGroup -ErrorAction SilentlyContinue)) {
            New-PnPGroup -Title $TriageGroup -ErrorAction Stop | Out-Null
            Set-PnPGroupPermissions -Identity $TriageGroup -AddRole "Contribute" -ErrorAction Stop
            Write-Host "Created group $TriageGroup (Contribute)" -ForegroundColor Green
        } Else {
            Write-Host "Group $TriageGroup already exists" -ForegroundColor Gray
        }
    } Else {
        If (-not $Existing) { Write-Host "[TEST] Would create list '$ListName'" -ForegroundColor Cyan }
        ForEach ($F in $Fields) { Write-Host "[TEST] Would add field $($F.Name) ($($F.Type))" -ForegroundColor Cyan }
        Write-Host "[TEST] Would set defaults: Priority=Normal, Status=New; DueDate date-only" -ForegroundColor Cyan
        Write-Host "[TEST] Would index: $($Indexes -join ', ')" -ForegroundColor Cyan
        Write-Host "[TEST] Would create group '$TriageGroup' with Contribute" -ForegroundColor Cyan
    }

} Catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
} Finally {
    Disconnect-PnPOnline
}
```

- **Idempotent by design.** It checks for the list, each field, and the group before creating them, so you can rerun it safely after adding a column to `$Fields`.
- **`-InternalName` is fixed at creation.** These internal names (`RequestDescription`, `AssignedTo`, ...) are exactly what `RequestService.ts` selects and writes. Renaming a display name later is harmless; changing an internal name breaks the app.
- **`$Fields` choices must match the TypeScript unions** in `Request.ts`. Nothing links the two automatically. Add a status in one place and you must add it in the other.
- **`$Indexes` covers every `$filter` column** the list page uses: `Status`, `Category`, and `Author` (filtered as `AuthorId`). `AssignedTo` is indexed for future "assigned to me" views.
- **`DefaultValue = "New"`** is why the form never sends a status on create. SharePoint fills it in.
- **`DisplayFormat = 0`** makes Due Date date-only. That pairs with `toDateOnlyIso` in the form.
- **The triage group gets Contribute on the whole site.** The list itself keeps inherited permissions, so every site member can also edit any request through REST or the list UI. The app's triage rules are only enforced in the UI. If that matters, break inheritance on the list and give requesters Contribute with item-level "edit own items only" (list settings → Advanced).
- **`$TestRun` defaults to `$true`**, so a first run only prints what it would do. Set it to `$false` in `config.local.ps1` (or at the top of the script) to make changes.
- **Tenant values live in `scripts/config.local.ps1`**, which is gitignored and dot-sourced after the placeholders. The committed script holds only placeholders; `config.sample.ps1` shows the shape.

### scripts/Deploy-RequestTracker.ps1

```powershell
#------------------------------------------------------
# CONFIGURATION - update these values before running
# Real values can go in scripts/config.local.ps1 (gitignored);
# anything set there overrides the placeholders below.
#------------------------------------------------------
$TenantURL     = "https://yourtenant.sharepoint.com"
$ClientId      = "00000000-0000-0000-0000-000000000000"   # your PnP PowerShell app registration
$PackagePath   = Join-Path $PSScriptRoot "..\sharepoint\solution\request-tracker.sppkg"
$TestRun       = $true    # Set to $false to upload and publish

$LocalConfig = Join-Path $PSScriptRoot "config.local.ps1"
If (Test-Path $LocalConfig) { . $LocalConfig }

#------------------------------------------------------
# CONNECT
#------------------------------------------------------
Import-Module PnP.PowerShell -ErrorAction Stop
Connect-PnPOnline -Url $TenantURL -Interactive -ClientId $ClientId -ErrorAction Stop

#------------------------------------------------------
# MAIN LOGIC
#------------------------------------------------------
Try {
    If ($TestRun) { Write-Host "TEST RUN - no changes will be made." -ForegroundColor Yellow }

    # Package checks
    If (-not (Test-Path $PackagePath)) { Throw "Package not found: $PackagePath - run 'npm run build' first." }
    $Pkg = Get-Item $PackagePath
    Write-Host ("Package: {0} ({1:N0} KB, built {2})" -f $Pkg.Name, ($Pkg.Length / 1KB), $Pkg.LastWriteTime) -ForegroundColor Gray

    # Find the tenant app catalog
    $CatalogURL = Get-PnPTenantAppCatalogUrl -ErrorAction Stop
    If (-not $CatalogURL) { Throw "No tenant app catalog found. Create one: SharePoint admin center > More features > Apps > Open." }
    Write-Host "App catalog: $CatalogURL" -ForegroundColor Gray

    # Show what's there now
    $Existing = Get-PnPApp -Scope Tenant -ErrorAction SilentlyContinue | Where-Object { $_.Title -like "*request-tracker*" }
    If ($Existing) {
        Write-Host "Currently deployed: $($Existing.Title) v$($Existing.InstalledVersion) (deployed: $($Existing.Deployed))" -ForegroundColor Gray
    } Else {
        Write-Host "Not deployed yet - this will be the first upload." -ForegroundColor Gray
    }

    If (-not $TestRun) {
        $App = Add-PnPApp -Path $PackagePath -Scope Tenant -Publish -SkipFeatureDeployment -Overwrite -ErrorAction Stop
        Write-Host "Uploaded and published: $($App.Title) ($($App.Id))" -ForegroundColor Green
        Write-Host "Available on every site (tenant-wide). Create the app page next." -ForegroundColor Green
    } Else {
        Write-Host "[TEST] Would upload $($Pkg.Name) to $CatalogURL, publish it tenant-wide, overwriting any existing copy" -ForegroundColor Cyan
    }

} Catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
} Finally {
    Disconnect-PnPOnline
}
```

- **`$PackagePath` is relative to the script** (`$PSScriptRoot\..\sharepoint\solution\`), which is where the build writes the package, so it works from any clone location. The `.gitignore` excludes that folder, so the package is never committed.
- **`Get-PnPTenantAppCatalogUrl`** fails fast with a clear message if the tenant has no app catalog yet.
- **`-Publish -SkipFeatureDeployment`** deploys tenant-wide in one step: no "add an app" per site. It works because `package-solution.json` has `skipFeatureDeployment: true`. The two must agree.
- **`-Overwrite`** replaces the existing package for an update. Bump `version` in `package-solution.json` with each release so `InstalledVersion` tells you what's live.
- **`$ClientId` is your own Entra app registration** for PnP PowerShell. Since late 2024, PnP no longer ships a shared multi-tenant app, so `-Interactive` needs one.

## Piecing it together

To go from a clean clone to a working app page, run these steps in order. The list has to exist before the app loads, and the package has to be deployed before the page can use it.

1. **Clone and install.** Node 22, 24 or 26 works, per `engines` in `package.json`.

   ```powershell
   git clone https://github.com/MetaShawn/spfx-request-tracker.git
   cd spfx-request-tracker
   npm install
   ```
2. **Provision the list.** Copy `scripts/config.sample.ps1` to `scripts/config.local.ps1` and fill in your tenant URL, site URL and client ID. Run `scripts/Provision-RequestsList.ps1` once as-is to preview (`$TestRun` defaults to `$true`), then again with `$TestRun = $false`.
3. **Add triagers.** Put people in the **Request Triage** group (Site settings → People and groups). Site admins count as triagers automatically.
4. **Debug locally (optional).** Set `initialPage` in `config/serve.json` to a page on the dev site, run `npm start`, and load the debug manifests with the SPFx developer toolbar. The Online workbench was retired on Dec 1, 2026.
5. **Build the package.**

   ```powershell
   npm run build
   ```

   This runs `heft test --clean --production` then `heft package-solution --production`, writing `sharepoint\solution\request-tracker.sppkg`.
6. **Deploy.** Run `scripts/Deploy-RequestTracker.ps1`. It uploads the package to the tenant app catalog and publishes it tenant-wide.
7. **Create the app page.** On the site: New → Page, choose the app page option, and pick **Request Tracker**. Name it something like `Requests.aspx`. If the list or group names differ from the defaults, set them in the web part's property pane.
8. **Ship an update.** Bump `version` in `config/package-solution.json`, then repeat steps 5 and 6. Existing app pages pick up the new code; nothing on the page needs to change.

To start a new SPA from this one, copy the pattern, not the IDs. Scaffold fresh with `yo @microsoft/sharepoint` so the solution and component GUIDs are new, then bring over `models`, `services`, `AppContext`, the `HashRouter` setup in `App.tsx`, and the two scripts.
