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