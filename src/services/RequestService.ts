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